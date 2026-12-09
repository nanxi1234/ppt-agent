import pytest

from src.local_preview import LocalPreviewError, plan_local_preview
from src.models import ImageAsset, ImageFill, SourceBundle, SourceSection, TableAsset, TemplateSchema, TemplateSlideSchema, TemplateSlot


def _schema(*slots_by_slide):
    return TemplateSchema(
        template_name="template.pptx", template_sha256="ef" * 32,
        slide_width_emu=12192000, slide_height_emu=6858000,
        slides=[
            TemplateSlideSchema(template_slide_index=index, layout_type="preview", semantic_role="内容", slots=list(slots))
            for index, slots in enumerate(slots_by_slide)
        ],
    )


def _slot(slot_id, kind, **limits):
    return TemplateSlot(slot_id=slot_id, shape_id=1, slot_type=kind, role=limits.pop("role", kind), **limits)


def _source(text):
    return SourceSection(section_id="text_1", source_id="source_1", title="业务进展", content_markdown=text)


def test_title_only_template_can_show_text_across_pages_without_breaking_numeric_value():
    slot = _slot("title", "text", role="slide_title", max_chars=12, max_bullets=1)
    bundle = SourceBundle(bundle_id="local", sections=[_source("营业收入同比增长至12345.67万元。\n已完成验收。")])
    plan = plan_local_preview(_schema((slot,)), bundle)
    excerpts = [text for page in plan.slides for text in page.slot_fills["title"].paragraphs]
    assert len(plan.slides) > 1
    assert all(len(text) <= 12 for text in excerpts)
    assert any("12345.67万元" in text for text in excerpts)
    assert "".join(excerpts) == bundle.sections[0].content_markdown.replace("\n", "")


def test_upload_preview_uses_native_table_and_image_slots_and_keeps_real_cells():
    table_slot = _slot("table", "table", max_rows=2, max_cols=2)
    image_slot = _slot("image", "image", aspect_ratio=2)
    bundle = SourceBundle(bundle_id="local", tables=[TableAsset(
        source_id="source_1", table_id="table_1", title="营收", headers=["区域", "收入", "利润"],
        rows=[["东部", "25万元", "11万元"], ["西部", "30万元", "12万元"]],
    )], images=[ImageAsset(
        source_id="source_2", image_id="image_1", local_path="arch.png", md5="ab" * 16,
        width=600, height=300, aspect_ratio=2, caption="原图",
    )])
    plan = plan_local_preview(_schema((table_slot,), (image_slot,)), bundle)
    fills = [page.slot_fills["table"] for page in plan.slides[:-1]]
    assert len(fills) == 4
    assert [fill.rows[0] for fill in fills] == [["东部", "25万元"], ["西部", "30万元"], ["11万元"], ["12万元"]]
    assert all(len(fill.rows) + bool(fill.headers) <= 2 for fill in fills)
    assert plan.slides[-1].slot_fills["image"] == ImageFill(image_id="image_1")


def test_incompatible_upload_reports_error():
    image_slot = _slot("image", "image", aspect_ratio=2)
    with pytest.raises(LocalPreviewError, match="没有可放入模板"):
        plan_local_preview(_schema((image_slot,)), SourceBundle(bundle_id="local", sections=[_source("真实内容")]))


def test_local_preview_has_a_bounded_page_count():
    slot = _slot("body", "text", max_chars=8, max_bullets=1)
    sections = [
        SourceSection(
            section_id=f"text_{index}",
            source_id="source_1",
            title=f"第 {index} 节",
            content_markdown="这是用于测试本地预览分页上限的正文内容。",
        )
        for index in range(100)
    ]
    bundle = SourceBundle(bundle_id="local", sections=sections)
    plan = plan_local_preview(_schema((slot,)), bundle)
    assert len(plan.slides) <= 14
    assert any("最多生成 14 页" in warning for warning in bundle.warnings)
