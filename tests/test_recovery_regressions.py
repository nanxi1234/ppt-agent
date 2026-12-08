import json
from types import SimpleNamespace

from pptx import Presentation
from pptx.util import Inches

from src.models import (
    Outline, SlidePagePlan, SlidePlan, SourceBundle, SourceSection, TemplateSchema, TemplateSlideSchema,
    TemplateSlot, TextFill,
)
from src.planner import _source_context, _trim_redundant_continuations, plan_deck
from src.pptx_builder import build_pptx
from src.template_analyzer import analyze_template
from src.text_overflow import complete_title


class StubModel:
    def __init__(self, responder):
        self.responder = responder
        self.requests = []

    def complete(self, prompt, response_model):
        payload = json.loads(prompt.rsplit("\n\n", 1)[1])
        self.requests.append((response_model, payload))
        return response_model.model_validate(self.responder(response_model, payload))


def test_agenda_badges_are_classified_and_kept_nonwritable(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    for number in range(1, 8):
        box = slide.shapes.add_textbox(Inches(7.5), Inches(0.5 + number * 0.35), Inches(0.65), Inches(0.28))
        box.text = f"{number:02d}"
    slide.shapes.add_textbox(Inches(3.5), Inches(1.2), Inches(3.5), Inches(0.28)).text = "研究背景与意义"
    template = tmp_path / "agenda.pptx"
    deck.save(template)

    schema = analyze_template(template, tmp_path / "schema.json", no_vlm=True)
    layout = schema.slides[0]
    badges = sorted(
        (slot for slot in layout.slots if slot.slot_role == "badge_or_index"),
        key=lambda slot: slot.sample_text,
    )
    assert layout.layout_type == "agenda"
    assert [slot.sample_text for slot in badges] == [f"{number:02d}" for number in range(1, 8)]
    assert all(not slot.writable for slot in badges)


def test_content_item_number_is_not_replaced_by_generated_copy(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    number = slide.shapes.add_textbox(Inches(0.4), Inches(2.1), Inches(0.5), Inches(0.5))
    number.text = "01"
    label = slide.shapes.add_textbox(Inches(1), Inches(2.1), Inches(3), Inches(0.5))
    label.text = "已达成共识"
    template = tmp_path / "content-number.pptx"
    deck.save(template)

    schema = analyze_template(template, tmp_path / "schema.json", no_vlm=True)
    badge = next(slot for slot in schema.slides[0].slots if slot.shape_id == number.shape_id)
    assert badge.slot_role == "badge_or_index"
    assert badge.role == "badge_or_index"
    assert not badge.writable


def test_continuation_title_uses_a_complete_phrase_without_ellipsis():
    title = complete_title("DeepSeek-R1：强化学习激发大模型推理能力", 9, "（续）")
    assert "…" not in title and "..." not in title
    assert title.endswith("（续）")
    assert 0 < len(title) <= 9


def test_seventy_point_panel_is_a_body_slot(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    title = slide.shapes.add_textbox(Inches(0.4), Inches(0.6), Inches(8), Inches(0.6))
    title.text = "国内外研究进展"
    body = slide.shapes.add_textbox(Inches(0.5), Inches(1.7), Inches(3.4), Inches(70 / 72))
    body.text = "国外研究起步较早，方法与实证证据相对成熟。"
    slide.shapes.add_picture(
        __import__("io").BytesIO(_png()), Inches(4.5), Inches(1.2), Inches(4), Inches(3)
    )
    template = tmp_path / "figure-text.pptx"
    deck.save(template)

    schema = analyze_template(template, tmp_path / "schema.json", no_vlm=True)
    slot = next(slot for slot in schema.slides[0].slots if slot.shape_id == body.shape_id)
    assert slot.slot_role == "body_slot"
    assert slot.min_body_chars == 12


def test_body_label_is_expanded_from_grounded_source():
    template = TemplateSchema(
        template_name="template.pptx", template_sha256="ab" * 32,
        slide_width_emu=12192000, slide_height_emu=6858000,
        slides=[TemplateSlideSchema(
            template_slide_index=0, layout_type="left_text_right_image", semantic_role="图文页",
            slots=[
                TemplateSlot(slot_id="title", shape_id=1, slot_type="text", role="slide_title",
                             slot_role="title", max_chars=20, max_bullets=1),
                TemplateSlot(slot_id="body", shape_id=2, slot_type="text", role="left_panel_title",
                             slot_role="body_slot", min_body_chars=12, max_chars=80, max_bullets=2),
            ],
        )],
    )
    source = SourceSection(
        source_id="paper", section_id="sec_1", title="方法",
        content_markdown="研究表明，PPO通过近端策略优化提升训练稳定性并控制更新幅度。",
    )

    def respond(model, payload):
        if model is Outline:
            return {"deck_title": "研究进展", "slides": [{
                "title": "方法进展", "template_slide_index": 0, "section_ids": ["sec_1"],
            }]}
        if model is SlidePagePlan:
            return {
                "page_number": payload["page_number"],
                "template_slide_index": 0,
                "slot_fills": {
                    "title": {"type": "text", "paragraphs": ["方法进展"]},
                    "body": {"type": "text", "paragraphs": ["PPO"]},
                },
            }
        assert model is TextFill
        return {"type": "text", "paragraphs": ["PPO"]}

    result = plan_deck(
        template, SourceBundle(bundle_id="paper", sections=[source]),
        client=StubModel(respond), max_context_chars=2000,
    )
    body = "\n".join(result.slides[0].slot_fills["body"].paragraphs)
    assert "PPO" in body
    assert len([char for char in body if "\u3400" <= char <= "\u9fff"]) >= 12


def test_long_source_summary_keeps_missing_numeric_evidence_without_full_fallback():
    text = ("研究过程与背景说明。" * 30) + "最终可用率99.98%。"

    class SummaryModel:
        def complete(self, prompt, response_model):
            assert response_model.__name__ == "SourceSummary"
            return SimpleNamespace(content_markdown="研究过程摘要。")

    context = _source_context(
        SourceBundle(bundle_id="paper", sections=[SourceSection(
            source_id="paper", section_id="sec_1", title="结果", content_markdown=text,
        )]),
        SummaryModel(),
        limit=160,
    )
    summary = context["source_summaries"]["paper"]
    assert len(summary) <= 160
    assert "99.98%" in summary
    assert summary != text


def test_thin_continuation_with_only_a_short_label_is_dropped():
    layout = TemplateSlideSchema(
        template_slide_index=0, layout_type="body", semantic_role="正文",
        slots=[
            TemplateSlot(slot_id="title", shape_id=1, slot_type="text", role="slide_title"),
            TemplateSlot(slot_id="body", shape_id=2, slot_type="text", role="body"),
        ],
    )
    pages = [
        SlidePagePlan(page_number=1, template_slide_index=0, slot_fills={
            "title": TextFill(paragraphs=["训练流程"]),
            "body": TextFill(paragraphs=["完整正文说明训练流程与奖励设计。"]),
        }),
        SlidePagePlan(page_number=2, template_slide_index=0, slot_fills={
            "title": TextFill(paragraphs=["训练流程（续）"]),
            "body": TextFill(paragraphs=["数据"]),
        }),
    ]
    result = _trim_redundant_continuations(pages, [layout])
    assert result == pages[:1]


def test_builder_restores_agenda_badges_after_other_text(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    badges = []
    for number in range(1, 8):
        box = slide.shapes.add_textbox(Inches(7.5), Inches(0.5 + number * 0.35), Inches(0.65), Inches(0.28))
        box.text = "02"
        badges.append(TemplateSlot(
            slot_id=f"badge_{number}", shape_id=box.shape_id, slot_type="text", role="badge_or_index",
            slot_role="badge_or_index", writable=False, sample_text=f"{number:02d}",
        ))
    template = tmp_path / "agenda.pptx"
    deck.save(template)
    schema = TemplateSchema(
        template_name=template.name, template_sha256="ab" * 32,
        slide_width_emu=deck.slide_width, slide_height_emu=deck.slide_height,
        slides=[TemplateSlideSchema(
            template_slide_index=0, layout_type="agenda", semantic_role="目录", slots=badges,
        )],
    )
    output = tmp_path / "output.pptx"
    build_pptx(
        template, schema, SourceBundle(bundle_id="fixture"),
        SlidePlan(deck_title="目录", slides=[SlidePagePlan(page_number=1, template_slide_index=0)]),
        output,
    )
    assert [shape.text for shape in Presentation(output).slides[0].shapes] == [
        f"{number:02d}" for number in range(1, 8)
    ]


def _png():
    from io import BytesIO
    from PIL import Image

    output = BytesIO()
    Image.new("RGB", (320, 180), "white").save(output, "PNG")
    return output.getvalue()
