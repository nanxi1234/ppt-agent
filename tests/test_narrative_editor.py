from src.models import (
    NarrativePageEdit,
    NarrativePlanReview,
    SlidePagePlan,
    SlidePlan,
    TemplateSchema,
    TemplateSlideSchema,
    TemplateSlot,
    TableFill,
    TextFill,
)
from src.planner import (
    _deterministic_editorial_prune,
    _editorial_review,
    _ensure_story_boundaries,
    _promote_table_charts,
)


class EditorClient:
    def complete(self, prompt, response_model):
        assert response_model is NarrativePlanReview
        return NarrativePlanReview(
            deck_title="测试研究汇报",
            pages=[
                NarrativePageEdit(source_page=1, title="封面", takeaway=""),
                NarrativePageEdit(source_page=2, title="方法带来稳定增益", takeaway="本页说明方法机制。"),
                NarrativePageEdit(source_page=4, title="主结果达到 95.2%", takeaway="完整模型准确率达到 95.2%。"),
            ],
        )


def _schema() -> TemplateSchema:
    layout = TemplateSlideSchema(
        template_slide_index=0,
        layout_type="one_column",
        semantic_role="正文",
        slots=[
            TemplateSlot(shape_id=1, slot_id="title", slot_type="text", role="slide_title", max_chars=30, max_bullets=1),
            TemplateSlot(shape_id=2, slot_id="body", slot_type="text", role="body", max_chars=80, max_bullets=2),
            TemplateSlot(shape_id=3, slot_id="aside", slot_type="text", role="body", max_chars=80, max_bullets=2),
        ],
    )
    return TemplateSchema(
        template_name="template.pptx",
        template_sha256="a" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[layout],
    )


def test_editorial_review_rewrites_titles_and_drops_blank_pages():
    slides = []
    for number in range(1, 16):
        fills = {"title": TextFill(paragraphs=[f"旧标题 {number}"])}
        if number in {2, 4}:
            fills["body"] = TextFill(paragraphs=[
                "完整模型准确率达到 95.2%。" if number == 4 else "这是具有充分信息量的正文内容。"
            ])
        slides.append(SlidePagePlan(page_number=number, template_slide_index=0, slot_fills=fills))
    result = _editorial_review(SlidePlan(deck_title="旧标题", slides=slides), _schema(), EditorClient(), [])
    assert len(result.slides) == 3
    assert [slide.slot_fills["title"].paragraphs[0] for slide in result.slides] == [
        "封面",
        "方法带来稳定增益",
        "主结果达到 95.2%",
    ]
    assert result.slides[1].slot_fills["aside"].paragraphs == ["本页说明方法机制。"]


def test_deterministic_editorial_prune_never_exceeds_twelve_pages():
    slides = [
        SlidePagePlan(
            page_number=number,
            template_slide_index=0,
            slot_fills={
                "title": TextFill(paragraphs=[f"标题 {number}"]),
                "body": TextFill(paragraphs=["可核对正文。" * (number + 1)]),
            },
        )
        for number in range(1, 21)
    ]
    result = _deterministic_editorial_prune(SlidePlan(deck_title="测试", slides=slides), _schema())
    assert len(result.slides) == 12
    assert [slide.page_number for slide in result.slides] == list(range(1, 13))


def test_numeric_table_page_is_promoted_to_chart_layout():
    table_layout = TemplateSlideSchema(
        template_slide_index=0,
        layout_type="table_page",
        semantic_role="表格",
        visual_archetype="native_table_plus_notes",
        slots=[
            TemplateSlot(shape_id=1, slot_id="title", slot_type="text", role="slide_title", max_chars=30),
            TemplateSlot(shape_id=2, slot_id="table", slot_type="table", role="comparison_table"),
        ],
    )
    chart_layout = TemplateSlideSchema(
        template_slide_index=1,
        layout_type="chart_with_commentary",
        semantic_role="图表",
        visual_archetype="chart_with_commentary",
        slots=[
            TemplateSlot(shape_id=3, slot_id="title", slot_type="text", role="slide_title", max_chars=30),
            TemplateSlot(shape_id=4, slot_id="body", slot_type="text", role="body", max_chars=100),
            TemplateSlot(shape_id=5, slot_id="image", slot_type="image", role="visual", width_in=6, height_in=3.5),
        ],
    )
    schema = TemplateSchema(
        template_name="template.pptx",
        template_sha256="b" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[table_layout, chart_layout],
    )
    plan = SlidePlan(
        deck_title="结果",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            slot_fills={
                "title": TextFill(paragraphs=["不同模型准确率"]),
                "table": TableFill(
                    headers=["模型", "准确率"],
                    rows=[["基线", "80.0%"], ["完整模型", "95.2%"]],
                ),
            },
        )],
    )
    result = _promote_table_charts(plan, schema, [])
    assert result.slides[0].template_slide_index == 1
    assert result.slides[0].chart_table is not None
    assert "table" not in result.slides[0].slot_fills


def test_story_boundaries_restore_cover_and_closing_roles():
    cover = TemplateSlideSchema(
        template_slide_index=0,
        layout_type="cover",
        semantic_role="封面",
        visual_archetype="cover",
        slots=[
            TemplateSlot(shape_id=1, slot_id="cover_title", slot_type="text", role="body", max_chars=40),
            TemplateSlot(shape_id=2, slot_id="cover_sub", slot_type="text", role="body", max_chars=80),
        ],
    )
    body = TemplateSlideSchema(
        template_slide_index=1,
        layout_type="one_column",
        semantic_role="正文",
        slots=[TemplateSlot(shape_id=3, slot_id="body", slot_type="text", role="body", max_chars=80)],
    )
    closing = TemplateSlideSchema(
        template_slide_index=2,
        layout_type="closing",
        semantic_role="致谢",
        visual_archetype="closing",
        slots=[],
    )
    schema = TemplateSchema(
        template_name="template.pptx",
        template_sha256="c" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[cover, body, closing],
    )
    plan = SlidePlan(
        deck_title="完整研究标题",
        slides=[
            SlidePagePlan(
                page_number=1,
                template_slide_index=1,
                slot_fills={"body": TextFill(paragraphs=["研究结论"])},
            )
        ],
    )
    result = _ensure_story_boundaries(plan, schema)
    assert [page.template_slide_index for page in result.slides] == [0, 1, 2]
    assert result.slides[0].slot_fills
    assert result.slides[-1].template_slide_index == 2
