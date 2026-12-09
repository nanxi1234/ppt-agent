import json
from threading import Barrier

import pytest

from src.llm_client import ModelError
from src.models import (
    ImageAsset, ImageFill, Outline, SlidePagePlan, SourceBundle, SourceSection, SourceSummary, TableAsset,
    TemplateSchema, TemplateSlideSchema, TemplateSlot, TextFill,
)
from src.planner import numeric_facts, plan_deck


class StubModel:
    def __init__(self, responder):
        self.responder = responder
        self.requests = []

    def complete(self, prompt, response_model):
        payload = json.loads(prompt.rsplit("\n\n", 1)[1])
        self.requests.append((response_model, payload))
        return response_model.model_validate(self.responder(response_model, payload))


def schema(body_chars=30, table=False):
    slots = [
        TemplateSlot(slot_id="title", shape_id=1, role="slide_title", slot_type="text", max_chars=20, max_bullets=1),
        TemplateSlot(slot_id="body", shape_id=2, role="body", slot_type="text", max_chars=body_chars, max_bullets=1),
    ]
    if table:
        slots.append(TemplateSlot(slot_id="table", shape_id=3, role="comparison_table", slot_type="table", max_rows=3, max_cols=2))
    return TemplateSchema(
        template_name="template.pptx", template_sha256="ab" * 32,
        slide_width_emu=12192000, slide_height_emu=6858000,
        slides=[TemplateSlideSchema(template_slide_index=0, layout_type="body", semantic_role="内容", slots=slots)],
    )


def section(source_id="src_1", section_id="sec_1", text="可用率25%"):
    return SourceSection(source_id=source_id, section_id=section_id, title="核心指标", content_markdown=text)


def outline(**changes):
    return {"deck_title": "指标汇报", "slides": [{
        "title": "核心指标", "template_slide_index": 0, "section_ids": ["sec_1"], **changes,
    }]}


def fill_page(payload, **fills):
    return {"page_number": payload["page_number"], "template_slide_index": 0, "slot_fills": fills}


def test_split_oversized_topic_and_pass_contiguous_raw_fragments():
    source = "第一部分可用率99.98%，覆盖所有业务线。第二部分运维流程持续优化。第三部分交付覆盖所有业务地区。第四部分明确下一周期工作安排并跟进。"
    client = StubModel(lambda model, payload: outline() if model is Outline else fill_page(payload))
    result = plan_deck(schema(), SourceBundle(bundle_id="job", sections=[section(text=source)]), client=client, max_context_chars=2000)

    requests = [payload for model, payload in client.requests if model is SlidePagePlan]
    assert len(result.slides) == len(requests) > 1
    assert "".join(fragment["content_markdown"] for page in requests for fragment in page["sections"]) == source
    assert any("99.98%" in fragment["content_markdown"] for page in requests for fragment in page["sections"])
    assert [page.slot_fills["title"].paragraphs[0] for page in result.slides] == [
        f"核心指标（{n}/{len(requests)}）" for n in range(1, len(requests) + 1)
    ]


def test_short_summary_stays_on_one_page_even_when_reference_text_is_long():
    reference = "详细的历史背景和执行过程记录。" * 12 + "本次试验可用率为99.98%。"
    summary = "试验可用率达到99.98%。"

    def respond(model, payload):
        if model is Outline:
            return outline(estimated_chars=20)
        assert model is SlidePagePlan
        assert payload["sections"][0]["content_markdown"] == reference
        return fill_page(payload, body={"type": "text", "paragraphs": [summary]})

    client = StubModel(respond)
    bundle = SourceBundle(bundle_id="job", sections=[section(text=reference)])
    result = plan_deck(schema(), bundle, client=client, max_context_chars=2000)

    assert len(result.slides) == 1
    assert result.slides[0].slot_fills["body"].paragraphs == [summary]


@pytest.mark.parametrize("corrected", [True, False])
def test_wrong_slot_type_retries_only_that_slot_and_preserves_other_fills(corrected):
    def respond(model, payload):
        if model is Outline:
            return outline(estimated_chars=20)
        assert model is SlidePagePlan
        if len(payload["slots"]) == 1:
            assert payload["slots"][0]["slot_id"] == "table"
            table = {"type": "table", "headers": ["指标", "结果"], "rows": [["可用率", "25%"]]}
            return fill_page(payload, table=table) if corrected else fill_page(payload)
        return fill_page(payload, body={"type": "text", "paragraphs": ["可用率25%"]},
                         table={"type": "text", "paragraphs": ["指标"]})

    client = StubModel(respond)
    warnings = []
    plan = plan_deck(schema(table=True), SourceBundle(bundle_id="job", sections=[section()]), client=client,
                     max_context_chars=2000, warnings=warnings)
    fills = plan.slides[0].slot_fills
    assert fills["body"].paragraphs == ["可用率25%"]
    assert ("table" in fills) == corrected
    assert bool(warnings) != corrected


def test_overlapping_table_and_source_figure_are_preserved_on_separate_pages():
    template = schema(table=True)
    table = template.slides[0].slots[-1]
    table.bounds_emu = (20, 20, 80, 80)
    template.slides[0].slots.append(TemplateSlot(
        slot_id="figure", shape_id=4, slot_type="image", role="visual", bounds_emu=(45, 45, 90, 90),
    ))
    image = ImageAsset(image_id="img_1", source_id="src_1", local_path="chart.png", md5="ab" * 16,
                       width=400, height=400, aspect_ratio=1)

    def respond(model, payload):
        if model is Outline:
            return outline(estimated_chars=20, image_ids=[image.image_id])
        assert payload["overlapping_visual_slots"] == [["table", "figure"]]
        return fill_page(payload, table={"type": "table", "headers": ["指标"], "rows": [["25%"]]},
                         figure={"type": "image", "image_id": image.image_id})

    warnings = []
    bundle = SourceBundle(bundle_id="test", sections=[section()], images=[image])
    plan = plan_deck(template, bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)
    first, second = plan.slides
    assert list(first.slot_fills) == ["table", "title"]
    assert second.page_number == 2
    assert second.slot_fills["figure"] == ImageFill(image_id=image.image_id)
    assert "移到独立页面" in warnings[0]


def test_conflicting_figure_interval_keeps_point_estimate_and_rejects_uncited_image():
    template = schema(200)
    template.slides[0].slots.append(TemplateSlot(slot_id="figure", shape_id=4, slot_type="image", role="visual"))
    image = ImageAsset(image_id="img_1", source_id="src_1", local_path="chart.png", md5="ab" * 16,
                       width=400, height=400, aspect_ratio=1, visual_context="HR=0.789 (0.619, 1.004)")
    raw = section(text="事后亚组分析 HR=0.789 (0.519, 1.004)。")
    raw.related_image_ids = [image.image_id]

    def respond(model, payload):
        if model is Outline:
            return outline(estimated_chars=40)
        assert model is SlidePagePlan
        return fill_page(payload, figure={"type": "image", "image_id": "not_cited"},
                         body={"type": "text", "paragraphs": [raw.content_markdown]})

    warnings = []
    bundle = SourceBundle(bundle_id="test", sections=[raw], images=[image])
    plan = plan_deck(template, bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)
    assert plan.slides[0].slot_fills["body"].paragraphs == ["事后亚组分析 HR 0.789。"]
    assert "figure" not in plan.slides[0].slot_fills
    assert any("置信区间" in warning for warning in warnings)
    assert any("不属于本页资料" in warning for warning in warnings)


def test_renumber_complete_model_pagination_after_programmatic_split():
    def respond(model, payload):
        if model is Outline:
            return {"deck_title": "指标汇报", "slides": [
                {"title": "核心指标（1/2）", "template_slide_index": 0, "section_ids": ["sec_1"]},
                {"title": "核心指标（2/2）", "template_slide_index": 0, "section_ids": ["sec_2"]},
            ]}
        return fill_page(payload)

    bundle = SourceBundle(bundle_id="job", sections=[
        section(text="第一部分详细解释了主要数据的收集方式。" * 4),
        section(section_id="sec_2", text="后续持续跟踪。"),
    ])
    result = plan_deck(schema(), bundle, client=StubModel(respond), max_context_chars=2000)
    assert len(result.slides) >= 3
    assert [page.slot_fills["title"].paragraphs[0] for page in result.slides] == [
        f"核心指标（{n}/{len(result.slides)}）" for n in range(1, len(result.slides) + 1)
    ]


@pytest.mark.parametrize("rewritten", ["可用率25%", "可用率26%"])
def test_overflow_rewrites_only_the_offending_slot_and_preserves_numbers(rewritten):
    def respond(model, payload):
        if model is Outline:
            return outline()
        if model is SlidePagePlan:
            return fill_page(payload, body={"type": "text", "paragraphs": ["这里需要报告本周期最主要的重要指标", "可用率25%"]})
        assert model is TextFill
        assert payload["slot_id"] == "body"
        assert payload["max_bullets"] == 1
        assert payload["max_chars"] == 13
        return {"type": "text", "paragraphs": [rewritten]}

    client = StubModel(respond)
    bundle = SourceBundle(bundle_id="job", sections=[section()])
    if rewritten == "可用率25%":
        result = plan_deck(schema(12), bundle, client=client, max_context_chars=2000)
        assert result.slides[0].slot_fills["body"].paragraphs == [rewritten]
    else:
        result = plan_deck(schema(12), bundle, client=client, max_context_chars=2000)
        paragraphs = [
            line for page in result.slides for fill in page.slot_fills.values()
            if isinstance(fill, TextFill) for line in fill.paragraphs
        ]
        assert "可用率25%" in "".join(paragraphs)
        assert "26%" not in "".join(paragraphs)
    assert [model for model, _ in client.requests].count(TextFill) == 1


def test_exhausted_rewrite_for_s0_7_keeps_a_downloadable_native_plan():
    template = schema()
    narrow = template.slides[0].slots[1]
    narrow.slot_id = "s0_7"
    narrow.max_chars = 6
    template.slides[0].slots.append(TemplateSlot(
        slot_id="s0_8", shape_id=8, role="body", slot_type="text", max_chars=50, max_bullets=2,
    ))
    original = ["华东可用率99.98%", "于2026-12-05确认"]

    def respond(model, payload):
        if model is Outline:
            return outline()
        if model is SlidePagePlan:
            return fill_page(payload, s0_7={"type": "text", "paragraphs": original})
        assert model is TextFill and payload["slot_id"] == "s0_7"
        return {"type": "text", "paragraphs": original}

    client = StubModel(respond)
    bundle = SourceBundle(bundle_id="job", sections=[section(text="；".join(original))])
    result = plan_deck(template, bundle, client=client, max_context_chars=2000)
    assert len(result.slides) == 1
    assert result.slides[0].slot_fills["title"].paragraphs == ["核心指标"]
    assert result.slides[0].slot_fills["s0_8"].paragraphs == original
    assert "s0_7" not in result.slides[0].slot_fills
    assert [model for model, _ in client.requests].count(TextFill) == 1


def test_decorative_10_in_s1_7_is_removed_and_progress_reaches_completed_page():
    template = schema()
    template.slides[0].template_slide_index = 1
    body = template.slides[0].slots[1]
    body.slot_id = "s1_7"
    warnings = []
    updates = []

    def respond(model, payload):
        if model is Outline:
            return outline(template_slide_index=1)
        if model is SlidePagePlan:
            return {**fill_page(payload, s1_7={"type": "text", "paragraphs": ["可用率25%", "10"]}), "template_slide_index": 1}
        assert model is TextFill
        assert payload["slot_id"] == "s1_7"
        assert payload["unverified_facts"] == ["10"]
        assert payload["allowed_facts"] == ["25%"]
        assert payload["paragraphs"] == ["10"]
        assert [item["section_id"] for item in payload["evidence"]["sections"]] == ["sec_1"]
        return {"type": "text", "paragraphs": []}

    bundle = SourceBundle(bundle_id="job", sections=[section(), section(section_id="sec_2", text="另一主题库存10件")])
    client = StubModel(respond)
    plan = plan_deck(
        template, bundle, client=client, max_context_chars=2000, warnings=warnings,
        progress=lambda *update: updates.append(update),
    )

    assert plan.slides[0].slot_fills["s1_7"].paragraphs == ["可用率25%"]
    assert len(warnings) == 1 and "（10）" in warnings[0]
    assert [kind for kind, _ in client.requests] == [Outline, SlidePagePlan, TextFill]
    assert updates[0][1:] == (None, None)
    assert any("2 段" in message and count is None for message, count, _ in updates)
    assert any("大纲" in message and count is None for message, count, _ in updates)
    assert any("正在编排" in message and (count, total) == (0, 1) for message, count, total in updates)
    assert updates[-1][1:] == (1, 1)


@pytest.mark.parametrize("repair_unavailable", [False, True])
def test_failed_numeric_repair_recovers_original_mixed_facts_and_leaves_other_content(repair_unavailable):
    template = schema()
    template.slides[0].slots[1].max_bullets = 2
    warnings = []
    exact_excerpt = "实收25万元，毛利率5%。"

    def respond(model, payload):
        if model is Outline:
            return outline()
        if model is SlidePagePlan:
            return fill_page(payload, body={"type": "text", "paragraphs": ["实收25亿元，毛利率5%。", "记录已经归档。"]})
        assert model is TextFill
        assert payload["unverified_facts"] == ["25亿元"]
        if repair_unavailable:
            raise ModelError("模拟请求失败")
        return {"type": "text", "paragraphs": ["实收25亿元，毛利率5%。"]}

    bundle = SourceBundle(bundle_id="job", sections=[section(text=f"{exact_excerpt}记录已经归档。")])
    client = StubModel(respond)
    plan = plan_deck(template, bundle, client=client, max_context_chars=2000, warnings=warnings)

    assert plan.slides[0].slot_fills["body"].paragraphs == [exact_excerpt, "记录已经归档。"]
    assert [kind for kind, _ in client.requests].count(TextFill) == 1
    assert len(warnings) == 1 and "25亿元" in warnings[0]


def test_grounded_values_and_units_pass_without_extra_model_calls_or_warnings():
    original = "甲区确认25万元，按2026-12-05数据。"

    def respond(model, payload):
        if model is Outline:
            return outline()
        assert model is SlidePagePlan
        return fill_page(payload, body={"type": "text", "paragraphs": [original]})

    bundle = SourceBundle(bundle_id="job", sections=[section(text=original)])
    client = StubModel(respond)
    warnings = []
    plan = plan_deck(schema(), bundle, client=client, max_context_chars=2000, warnings=warnings)

    assert plan.slides[0].slot_fills["body"].paragraphs == [original]
    assert [model for model, _ in client.requests] == [Outline, SlidePagePlan]
    assert warnings == []


def test_normal_paraphrase_with_equivalent_numeric_typography_passes_grounding():
    reference = "第１组纳入１，０００例，日剂量１０．００ mg，主要终点改善＜５．５０％。"
    paraphrase = "第1组共有1\u202f000例。每日给药10mg，主要终点改善低于5.5%。"

    def respond(model, payload):
        if model is Outline:
            return outline()
        assert model is SlidePagePlan
        return fill_page(payload, body={"type": "text", "paragraphs": [paraphrase]})

    warnings = []
    client = StubModel(respond)
    bundle = SourceBundle(bundle_id="job", sections=[section(text=reference)])
    plan = plan_deck(schema(100), bundle, client=client, max_context_chars=2000, warnings=warnings)
    assert plan.slides[0].slot_fills["body"].paragraphs == [paraphrase]
    assert [model for model, _ in client.requests] == [Outline, SlidePagePlan]
    assert warnings == []


@pytest.mark.parametrize(("source", "unsupported"), [
    ("10.0 mg", "10 g"),
    ("10.0 days", "10 weeks"),
    ("10.0%", "10个百分点"),
    ("10.0%", "0.10"),
    ("＜10.0％", "10%"),
    ("大约10.0%", "高于10%"),
    ("第１组", "第2组"),
    ("2026年12月05日", "2026年12月06日"),
    ("2026.10月", "2026.1月"),
])
def test_numeric_normalization_does_not_merge_different_facts(source, unsupported):
    assert numeric_facts(unsupported) - numeric_facts(source)


def test_equivalent_month_duration_units_are_grounded_without_converting_other_units():
    expected = {"18.2月"}
    for text in ("18.2个月", "18.2月", "１８．２０ months"):
        assert numeric_facts(text) == expected
    assert numeric_facts("18.2 m") != expected
    assert numeric_facts("18.2 weeks") != expected


def test_confidence_interval_separator_is_not_a_negative_sign():
    assert numeric_facts("HR 0.789 (0.619, 1.004)") == numeric_facts("HR 0.789 (0.619-1.004)")
    assert numeric_facts("差值 -1.004") == {"-1.004"}


def test_parallel_source_compression_preserves_exact_numeric_values():
    barrier = Barrier(2, timeout=5)
    source_texts = {
        "src_1": ("例行过程说明" * 10) + "甲区可用率99.98%。",
        "src_2": ("例行过程说明" * 10) + "乙区已于2026-12-05确认30万元。",
    }
    summaries = {"src_1": "甲区可用率99.98%。", "src_2": "乙区已于2026-12-05确认30万元。"}

    def respond(model, payload):
        if model is SourceSummary:
            barrier.wait()
            source_id = payload["source_id"]
            assert payload["content_markdown"] == source_texts[source_id]
            return {"content_markdown": summaries[source_id]}
        if model is Outline:
            materials = payload["materials"]
            assert materials["source_summaries"] == summaries
            assert all("content_markdown" not in item for item in materials["sections"])
            return outline(section_ids=[])
        return fill_page(payload)

    bundle = SourceBundle(bundle_id="job", sections=[
        section(source_id, f"sec_{n}", text) for n, (source_id, text) in enumerate(source_texts.items(), 1)
    ])
    plan_deck(schema(), bundle, client=StubModel(respond), max_context_chars=120)


def test_outline_cannot_introduce_numeric_title_facts():
    def respond(model, payload):
        if model is Outline:
            return outline(title="可用率75%")
        return fill_page(payload)

    client = StubModel(respond)
    warnings = []
    plan = plan_deck(
        schema(),
        SourceBundle(bundle_id="job", sections=[section()]),
        client=client,
        max_context_chars=2000,
        warnings=warnings,
    )
    assert "75%" not in json.dumps(plan.model_dump(mode="json"), ensure_ascii=False)
    assert any("大纲页标题含资料未覆盖的数字" in warning for warning in warnings)


def test_page_keeps_table_evidence_without_explicit_outline_table_id():
    source_section = section(text="汇总数据详见表格。")
    source_section.related_table_ids = ["table_1"]
    source_section.related_image_ids = ["img_1"]
    table = TableAsset(
        table_id="table_1", source_id="src_1", title="左栏研究", headers=["指标", "结果"], rows=[["可用率", "25%"]],
    )
    image = ImageAsset(
        image_id="img_1", source_id="src_1", local_path="/tmp/fig.png", md5="fixture",
        width=200, height=200, aspect_ratio=1, visual_context="图中某标签疑读为 88%",
    )
    bundle = SourceBundle(bundle_id="job", sections=[source_section], tables=[table], images=[image])

    def respond(model, payload):
        if model is Outline:
            assert payload["materials"]["tables"][0]["sample_rows"] == [["可用率", "25%"]]
            return outline()
        if model is SlidePagePlan:
            assert payload["tables"][0]["rows"] == [["可用率", "25%"]]
            assert payload["images"][0]["visual_context"].endswith("88%")
            return fill_page(payload, body={"type": "text", "paragraphs": ["可用率25%", "疑读88%"]})
        assert model is TextFill and payload["unverified_facts"] == ["88%"]
        return {"type": "text", "paragraphs": []}

    plan = plan_deck(schema(), bundle, client=StubModel(respond), max_context_chars=1000)
    assert plan.slides[0].slot_fills["body"].paragraphs == ["可用率25%"]


def test_planned_native_table_keeps_all_rows_when_fill_omits_table():
    source = TableAsset(
        table_id="table_1", source_id="src_1", title="主要结局", headers=["区间", "指标"],
        rows=[["基线", "25%"], ["随访", "30%"]],
    )
    bundle = SourceBundle(bundle_id="job", sections=[section()], tables=[source])

    def respond(model, payload):
        if model is Outline:
            assert payload["template_slides"][0]["table_sizes"] == [{"rows": 3, "columns": 2}]
            return outline(table_ids=[source.table_id])
        assert model is SlidePagePlan
        assert payload["preferred_table_ids"] == [source.table_id]
        return fill_page(payload, body={"type": "text", "paragraphs": ["可用率25%"]})

    plan = plan_deck(schema(table=True), bundle, client=StubModel(respond), max_context_chars=2000)
    table = plan.slides[0].slot_fills["table"]
    assert table.headers == source.headers and table.rows == source.rows


def test_table_rows_must_preserve_original_value_associations():
    table = TableAsset(table_id="table_1", source_id="src_1", title="结果", headers=["区域", "营收"], rows=[["甲区", "25万元"], ["乙区", "30万元"]])

    def respond(model, payload):
        if model is Outline:
            return outline(table_ids=["table_1"])
        return fill_page(payload, table={"type": "table", "headers": table.headers, "rows": [["甲区", "30万元"]]})

    bundle = SourceBundle(bundle_id="job", sections=[section()], tables=[table])
    warnings = []
    plan = plan_deck(schema(table=True), bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)
    output = plan.slides[0].slot_fills["table"]
    assert output.headers == table.headers
    assert output.rows == table.rows
    assert ["甲区", "30万元"] not in output.rows
    assert len(warnings) == 1 and "按原资料恢复" in warnings[0]


def test_distinct_reference_tables_match_independent_slots_and_preserve_native_order_and_capacity():
    spotlight = TableAsset(table_id="spotlight", source_id="src_1", title="SPOTLIGHT", headers=["指标", "治疗组"], rows=[
        ["PFS", "18.2个月"], ["OS", "28.1个月"], ["ORR", "63%"],
    ])
    glow = TableAsset(table_id="glow", source_id="src_1", title="GLOW", headers=["指标", "治疗组"], rows=[
        ["PFS", "8.2个月"], ["OS", "14.3个月"],
    ])
    template = schema(table=True)
    template.slides[0].slots.append(TemplateSlot(
        slot_id="table_2", shape_id=4, role="comparison_table", slot_type="table", max_rows=3, max_cols=2,
    ))

    def respond(model, payload):
        if model is Outline:
            return outline(table_ids=["spotlight", "glow"])
        return fill_page(payload,
            table={"type": "table", "headers": ["研究指标", "治疗时长"], "rows": [["SPOTLIGHT PFS", "18.2 months"]]},
            table_2={"type": "table", "headers": ["治疗组", "指标"], "rows": [["14.3个月", "OS"], ["8.2个月", "PFS"]]},
        )

    bundle = SourceBundle(bundle_id="job", sections=[section()], tables=[spotlight, glow])
    warnings = []
    plan = plan_deck(template, bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)

    first, second = (plan.slides[0].slot_fills[slot_id] for slot_id in ("table", "table_2"))
    assert first.headers == spotlight.headers and first.rows == spotlight.rows[:2]
    assert second.headers == glow.headers and second.rows == glow.rows
    assert len(warnings) == 2


def test_ambiguous_table_is_omitted_and_an_exact_neighbor_is_preserved():
    spotlight = TableAsset(table_id="spotlight", source_id="src_1", title="SPOTLIGHT", headers=["试验指标", "达到比例"], rows=[["PFS", "25%"]])
    glow = TableAsset(table_id="glow", source_id="src_1", title="GLOW", headers=spotlight.headers, rows=[["PFS", "40%"]])
    template = schema(table=True)
    template.slides[0].slots.append(TemplateSlot(
        slot_id="table_2", shape_id=4, role="comparison_table", slot_type="table", max_rows=3, max_cols=2,
    ))

    def respond(model, payload):
        if model is Outline:
            return outline(table_ids=["spotlight", "glow"])
        return fill_page(payload,
            table={"type": "table", "headers": spotlight.headers, "rows": spotlight.rows},
            table_2={"type": "table", "headers": ["终点", "结果"], "rows": [["SPOTLIGHT PFS", "40%"]]},
        )

    bundle = SourceBundle(bundle_id="job", sections=[section()], tables=[spotlight, glow])
    warnings = []
    plan = plan_deck(template, bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)

    assert plan.slides[0].slot_fills["table"].rows == spotlight.rows
    assert plan.slides[0].slot_fills["table_2"].rows == []
    assert len(warnings) == 1 and "来源无法唯一确认" in warnings[0]


def test_duplicate_trial_is_not_copied_into_a_neighbor_slot():
    spotlight = TableAsset(table_id="spotlight", source_id="src_1", title="SPOTLIGHT", headers=["指标", "结果"], rows=[["PFS", "25%"]])
    glow = TableAsset(table_id="glow", source_id="src_1", title="GLOW", headers=spotlight.headers, rows=[["PFS", "40%"]])
    template = schema(table=True)
    template.slides[0].slots.append(TemplateSlot(
        slot_id="table_2", shape_id=4, role="comparison_table", slot_type="table", max_rows=3, max_cols=2,
    ))

    def respond(model, payload):
        if model is Outline:
            return outline(table_ids=["spotlight", "glow"])
        return fill_page(payload,
            table={"type": "table", "headers": ["研究", "结果"], "rows": [["SPOTLIGHT", "25%"]]},
            table_2={"type": "table", "headers": spotlight.headers, "rows": spotlight.rows},
        )

    bundle = SourceBundle(bundle_id="job", sections=[section()], tables=[spotlight, glow])
    warnings = []
    plan = plan_deck(template, bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)

    assert plan.slides[0].slot_fills["table"].rows == []
    assert plan.slides[0].slot_fills["table_2"].rows == spotlight.rows
    assert len(warnings) == 1 and "重复表格" in warnings[0]


def test_table_from_prose_omits_rows_with_unverified_numbers():
    def respond(model, payload):
        if model is Outline:
            return outline()
        assert model is SlidePagePlan
        return fill_page(payload, table={
            "type": "table", "headers": ["区域", "营收"], "rows": [["甲区", "25万元"], ["乙区", "10"]],
        })

    bundle = SourceBundle(bundle_id="job", sections=[section(text="甲区实际营收25万元。")])
    warnings = []
    plan = plan_deck(schema(table=True), bundle, client=StubModel(respond), max_context_chars=2000, warnings=warnings)

    assert plan.slides[0].slot_fills["table"].rows == [["甲区", "25万元"]]
    assert len(warnings) == 1 and "表格" in warnings[0] and "（10）" in warnings[0]
