from pathlib import Path

from PIL import Image

from core.chart_sandbox import ChartSandboxEngine, ChartSeries, ChartSpec
from core.hero_visual import HeroVisualEngine
from src.distiller import DocumentDistiller
from src.models import (
    ImageFill,
    SlidePagePlan,
    SlidePlan,
    SourceBundle,
    SourceRecord,
    SourceSection,
    TableFill,
    TemplateSchema,
    TemplateSlideSchema,
    TemplateSlot,
    TextFill,
)
from src.visual_pipeline import VisualPipeline, chart_spec_from_table, speaker_notes_for_page


def _spec(kind):
    return ChartSpec(
        kind=kind,
        title="多模型实验结果",
        categories=["方法甲", "方法乙", "方法丙", "方法丁"],
        series=[
            ChartSeries(name="完整模型", values=[91.2, 88.5, 93.1, 90.4]),
            ChartSeries(name="基线模型", values=[87.4, 86.1, 88.3, 86.7]),
        ],
        unit="%",
        width_in=6.4,
        height_in=3.6,
        baseline=87.0,
    )


def test_chart_sandbox_renders_four_300_dpi_pngs_offline(tmp_path):
    engine = ChartSandboxEngine(dpi=300)
    for kind in ("grouped_bar", "horizontal_bar_delta", "ablation_waterfall", "multi_line_trend"):
        target = engine.render(_spec(kind), tmp_path / f"{kind}.png")
        assert target.is_file()
        with Image.open(target) as image:
            assert image.size == (round(6.4 * 300), round(3.6 * 300))
            dpi = image.info.get("dpi", (0, 0))
            assert round(dpi[0]) == 300
    long_spec = _spec("grouped_bar").model_copy(update={
        "categories": ["方法甲", "方法乙", "方法丙", "方法丁", "方法戊"],
        "series": [ChartSeries(name="完整模型", values=[91, 88, 93, 90, 92])],
    })
    assert engine.normalize(long_spec).kind == "horizontal_bar_delta"


def test_hero_visual_degrades_to_local_card_without_keys(tmp_path):
    target = tmp_path / "concept.png"
    result = HeroVisualEngine(timeout=0.1).generate_concept(
        "跨模态研究框架",
        ["输入对齐", "证据融合", "可解释评估"],
        ["#214E9B", "#4F8EF7", "#EEF5FF"],
        (5.2, 3.2),
        target,
        allow_remote=False,
    )
    assert result.used_fallback
    assert result.provider == "local_fallback"
    with Image.open(target) as image:
        assert image.size == (round(5.2 * 300), round(3.2 * 300))
        assert image.getbbox()


def test_conditional_distillation_keeps_verbatim_metric_ledger():
    bundle = SourceBundle(
        bundle_id="distill",
        sources=[
            SourceRecord(
                source_id="src_1", origin="paper.pdf", source_type="pdf",
                page_count=9, char_count=5200,
            ),
            SourceRecord(
                source_id="src_2", origin="report.pdf", source_type="pdf",
                page_count=4, char_count=2600,
            ),
        ],
        sections=[
            SourceSection(
                section_id="sec_1", source_id="src_1", title="实验结果",
                page_number=7,
                content_markdown="完整模型在基准A达到95.2%，比基线提升4.8个百分点。",
            ),
            SourceSection(
                section_id="sec_2", source_id="src_2", title="研究背景",
                page_number=2,
                content_markdown="研究关注跨模态证据融合与可解释评估。",
            ),
        ],
    )
    distiller = DocumentDistiller(max_chars=7000)
    assert distiller.should_distill(bundle)
    result = distiller.distill(bundle)
    assert result.doc_meta.source_count == 2
    assert result.doc_meta.page_count == 13
    assert {"95.2%", "4.8个百分点"} <= {metric.value for metric in result.key_metrics}
    assert all(metric.verbatim in bundle.sections[0].content_markdown for metric in result.key_metrics)
    assert result.key_metrics[0].page_number == 7


def test_visual_pipeline_replaces_stock_photo_and_writes_chinese_notes(tmp_path):
    schema = TemplateSchema(
        template_name="H160.pptx",
        template_sha256="ab" * 32,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        theme_colors={"accent1": "#214E9B", "accent2": "#4F8EF7", "lt2": "#EEF5FF"},
        slides=[TemplateSlideSchema(
            template_slide_index=0,
            layout_type="content",
            semantic_role="研究内容",
            visual_archetype="image_with_commentary",
            slots=[
                TemplateSlot(
                    slot_id="title", shape_id=1, slot_type="text", role="slide_title",
                    slot_role="title", max_chars=60,
                ),
                TemplateSlot(
                    slot_id="body", shape_id=2, slot_type="text", role="body",
                    slot_role="body_slot", max_chars=300,
                ),
                TemplateSlot(
                    slot_id="visual", shape_id=3, slot_type="image",
                    role="replaceable_stock_photo", must_replace=True,
                    aspect_ratio=16 / 9, width_in=5.6, height_in=3.15,
                ),
            ],
        )],
    )
    bundle = SourceBundle(
        bundle_id="visual",
        sources=[SourceRecord(source_id="src_1", origin="paper.pdf", source_type="pdf")],
        sections=[SourceSection(
            section_id="sec_1", source_id="src_1", title="方法概览",
            content_markdown="研究整合输入编码、证据融合与可解释评估三个模块。",
        )],
    )
    plan = SlidePlan(
        deck_title="方法概览",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            slot_fills={
                "title": TextFill(paragraphs=["跨模态研究框架"]),
                "body": TextFill(paragraphs=[
                    "输入编码负责统一表示。",
                    "证据融合负责跨模态对齐。",
                    "可解释评估用于核验结论。",
                ]),
            },
        )],
    )
    prepared = VisualPipeline(tmp_path).prepare(
        schema, bundle, plan, allow_remote_visuals=False
    )
    page = prepared.slides[0]
    assert page.visual_route == "ai_concept_illustration"
    assert isinstance(page.slot_fills["visual"], ImageFill)
    assert 120 <= len(page.speaker_notes) <= 180
    generated = next(image for image in bundle.images if image.image_id == page.slot_fills["visual"].image_id)
    assert generated.visual_origin == "fallback_concept"
    assert Path(generated.local_path).is_file()


def test_table_to_chart_spec_keeps_only_verbatim_numeric_rows():
    fill = TableFill(
        headers=["模型", "准确率", "召回率"],
        rows=[["完整模型", "92.1", "90.8"], ["基线", "87.4", "85.2"]],
    )
    spec = chart_spec_from_table(
        fill,
        title="实验结果",
        width_in=6,
        height_in=3,
        palette=["#214E9B", "#4F8EF7"],
    )
    assert spec is not None
    assert spec.categories == ["完整模型", "基线"]
    assert [series.values for series in spec.series] == [[92.1, 87.4], [90.8, 85.2]]

    layout = TemplateSlideSchema(
        template_slide_index=0,
        layout_type="content",
        semantic_role="结果",
        slots=[],
    )
    notes = speaker_notes_for_page(
        SlidePagePlan(page_number=1, template_slide_index=0, slot_fills={"t": fill}),
        layout,
    )
    assert 120 <= len(notes) <= 180
