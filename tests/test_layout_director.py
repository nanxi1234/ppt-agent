from src.layout_director import direct_slide_layouts, normalize_title
from src.models import (
    ImageFill,
    SlidePagePlan,
    SlidePlan,
    TableFill,
    TemplateSchema,
    TemplateSlideSchema,
    TemplateSlot,
    TextFill,
)


def _slot(
    slot_id: str,
    slot_type: str,
    role: str,
    *,
    width: float = 4.0,
    height: float = 1.0,
    max_chars: int = 80,
) -> TemplateSlot:
    return TemplateSlot(
        shape_id=abs(hash(slot_id)) % 100000 + 1,
        slot_id=slot_id,
        slot_type=slot_type,
        role=role,
        max_chars=max_chars,
        width_in=width,
        height_in=height,
        bounds_emu=(0, 0, int(width * 914400), int(height * 914400)),
    )


def _schema() -> TemplateSchema:
    cover = TemplateSlideSchema(
        template_slide_index=0,
        layout_type="cover",
        semantic_role="封面",
        visual_archetype="cover",
        slots=[
            _slot("cover_title", "text", "title", width=10, max_chars=18),
            _slot("cover_body", "text", "subtitle", width=8, max_chars=60),
            _slot("cover_image", "image", "hero", width=1, height=1),
        ],
    )
    cards = TemplateSlideSchema(
        template_slide_index=1,
        layout_type="three_column_cards",
        semantic_role="正文",
        visual_archetype="three_visual_cards",
        slots=[
            _slot("cards_title", "text", "slide_title", width=10, max_chars=18),
            _slot("card_1", "text", "column_1_body", width=2.5, max_chars=60),
            _slot("card_2", "text", "column_2_body", width=2.5, max_chars=60),
            _slot("card_3", "text", "column_3_body", width=2.5, max_chars=60),
        ],
    )
    evidence = TemplateSlideSchema(
        template_slide_index=2,
        layout_type="left_text_right_image",
        semantic_role="正文",
        visual_archetype="image_with_commentary",
        slots=[
            _slot("evidence_title", "text", "slide_title", width=10, max_chars=18),
            _slot("evidence_body", "text", "card_1_body", width=4.5, max_chars=90),
            _slot("evidence_image", "image", "visual", width=6.0, height=4.5),
        ],
    )
    table = TemplateSlideSchema(
        template_slide_index=3,
        layout_type="table_page",
        semantic_role="正文",
        visual_archetype="native_table_plus_notes",
        slots=[
            _slot("table_title", "text", "slide_title", width=10, max_chars=18),
            _slot("table_body", "text", "card_1_body", width=4.0, max_chars=90),
            _slot("table_1", "table", "comparison_table", width=7.0, height=3.0),
        ],
    )
    return TemplateSchema(
        template_name="quality.pptx",
        template_sha256="d" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[cover, cards, evidence, table],
    )


def test_normalize_title_uses_grounded_card_heading_instead_of_generic_title():
    schema = _schema()
    page = SlidePagePlan(
        page_number=1,
        template_slide_index=1,
        rationale="用一句话说明这一页展示的结果。",
        slot_fills={
            "cards_title": TextFill(paragraphs=["研究结果"]),
            "card_1": TextFill(paragraphs=["AIME准确率显著提升"]),
            "card_2": TextFill(paragraphs=["响应长度随训练增长"]),
            "card_3": TextFill(paragraphs=["顿悟时刻出现"]),
        },
    )
    assert normalize_title(page, schema.slides[1]) == "AIME准确率显著提升"


def test_content_page_cannot_reuse_cover_or_section_divider():
    schema = _schema()
    page = SlidePagePlan(
        page_number=2,
        template_slide_index=0,
        rationale="研究结果",
        slot_fills={
            "cover_title": TextFill(paragraphs=["研究结果"]),
            "cover_body": TextFill(paragraphs=["完整模型在多个基准上取得稳定提升。"]),
        },
    )
    result = direct_slide_layouts(
        SlidePlan(deck_title="测试", slides=[page]),
        schema,
    )
    assert result.slides[0].template_slide_index == 1
    assert result.slides[0].layout_archetype == "three_visual_cards"
    assert result.slides[0].slot_fills["cards_title"].paragraphs == ["完整模型在多个基准上取得稳定提升"]


def test_chart_page_moves_to_large_evidence_slot_and_keeps_chart_data():
    schema = _schema()
    page = SlidePagePlan(
        page_number=1,
        template_slide_index=1,
        rationale="研究结果",
        visual_route="sandbox_chart",
        chart_table=TableFill(
            headers=["模型", "准确率"],
            rows=[["基线", "80.0%"], ["完整模型", "95.2%"]],
        ),
        slot_fills={
            "cards_title": TextFill(paragraphs=["研究结果"]),
            "card_1": TextFill(paragraphs=["准确率提升"]),
            "card_2": TextFill(paragraphs=["基线对比"]),
            "card_3": TextFill(paragraphs=["结果稳定"]),
        },
    )
    result = direct_slide_layouts(
        SlidePlan(deck_title="测试", slides=[page]),
        schema,
    )
    directed = result.slides[0]
    assert directed.template_slide_index == 2
    assert directed.visual_route == "sandbox_chart"
    assert directed.chart_table is not None
    assert "evidence_image" not in directed.slot_fills


def test_parallel_text_content_gets_matching_card_capacity():
    schema = _schema()
    page = SlidePagePlan(
        page_number=2,
        template_slide_index=0,
        rationale="研究结果",
        slot_fills={
            "cover_title": TextFill(paragraphs=["研究结果"]),
            "cover_body": TextFill(paragraphs=["这是背景。"]),
        },
    )
    # The active page carries three parallel blocks even though the chosen
    # template page exposes only a cover title and subtitle.
    page.slot_fills["cover_body"] = TextFill(
        paragraphs=["方法带来稳定增益", "实验覆盖多个基准", "结论支持继续验证"]
    )
    result = direct_slide_layouts(
        SlidePlan(deck_title="测试", slides=[page]),
        schema,
    )
    directed = result.slides[0]
    assert directed.template_slide_index == 1
    assert all(
        directed.slot_fills[slot_id].paragraphs
        for slot_id in ("card_1", "card_2", "card_3")
    )


def test_short_numeric_page_is_not_treated_as_empty():
    schema = _schema()
    page = SlidePagePlan(
        page_number=2,
        template_slide_index=0,
        rationale="核心指标",
        slot_fills={
            "cover_title": TextFill(paragraphs=["核心指标"]),
            "cover_body": TextFill(paragraphs=["95.2%"]),
        },
    )
    result = direct_slide_layouts(
        SlidePlan(deck_title="测试", slides=[page]),
        schema,
    )
    assert len(result.slides) == 1
    assert "95.2%" in "".join(
        line
        for fill in result.slides[0].slot_fills.values()
        if isinstance(fill, TextFill)
        for line in fill.paragraphs
    )
