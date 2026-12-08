from hashlib import sha256
from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from src.models import SlidePagePlan, SlidePlan, SourceBundle, TextFill
from src.pptx_builder import build_pptx
from src.template_analyzer import analyze_template


def _text(slide, left, top, width, text, size=18):
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.42))
    run = shape.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size)
    return shape


def _content_page(prs, section_idx, *, sticky=False):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    nav = ["研究背景", "研究方法", "实验设计", "结果分析", "结论展望"]
    highlight = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.18),
        Inches(1.05 + section_idx * 0.82 - 0.05),
        Inches(1.45),
        Inches(0.48),
    )
    highlight.name = "Navigation highlight"
    highlight.fill.solid()
    highlight.fill.fore_color.rgb = RGBColor(0xDD, 0xEA, 0xFF)
    highlight.line.fill.background()
    for idx, label in enumerate(nav):
        shape = _text(slide, 0.28, 1.05 + idx * 0.82, 1.25, label, size=14)
        shape.name = f"Navigation {idx + 1}"
    title = _text(slide, 2.2, 0.65, 7.8, f"{nav[section_idx]}与关键发现", size=28)
    title.name = "Slide title"
    body = _text(slide, 2.2, 1.55, 8.5, "研究数据表明方法在多个公开基准上稳定提升了表现。", size=18)
    body.text_frame.word_wrap = True
    body.height = Inches(1.2)
    if sticky:
        note = _text(slide, 9.3, 5.7, 3.0, "校徽批量替换：请先删除原有校徽", size=10)
        note.name = "Floating vendor note"
        backing = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.2), Inches(5.62), Inches(3.3), Inches(0.65)
        )
        backing.fill.solid()
        backing.fill.fore_color.rgb = RGBColor(0xFF, 0xF3, 0xCD)
    return slide, backing if sticky else None


def _fixture(path):
    prs = Presentation()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1.2, 2.2, 10.5, "论文方法研究", size=40)

    sticky_slide, sticky_backing = _content_page(prs, 0, sticky=True)
    second, _ = _content_page(prs, 1)
    _content_page(prs, 2)

    image_bytes = BytesIO()
    Image.new("RGB", (1600, 900), "#6aa9e9").save(image_bytes, "PNG")
    image_bytes.seek(0)
    picture = second.shapes.add_picture(
        image_bytes, Inches(2.2), Inches(2.8), width=Inches(6.4)
    )
    picture.name = "Landscape stock photo"

    graduation = prs.slides.add_slide(prs.slide_layouts[6])
    _text(graduation, 1.6, 2.8, 10, "研究生时光与衷心地感谢我的导师XXX教授", size=32)

    closing = prs.slides.add_slide(prs.slide_layouts[6])
    _text(closing, 1.7, 2.9, 10, "感谢聆听，敬请批评指正", size=40)

    vendor = prs.slides.add_slide(prs.slide_layouts[6])
    _text(vendor, 1.4, 2.2, 8, "扫码观看视频教程", size=28)
    _text(vendor, 1.4, 3.1, 8, "HasonPPT 使用说明", size=20)
    qr = BytesIO()
    Image.new("RGB", (300, 300), "white").save(qr, "PNG")
    qr.seek(0)
    vendor.shapes.add_picture(qr, Inches(9.5), Inches(2.2), width=Inches(2))
    prs.save(path)
    return sticky_slide, sticky_backing, second, image_bytes.getvalue()


def test_commercial_cleaning_navigation_and_stock_photo_profile(tmp_path):
    template = tmp_path / "H160-like.pptx"
    sticky_slide, sticky_backing, picture_slide, picture_bytes = _fixture(template)

    schema = analyze_template(template, tmp_path / "profile.json", no_vlm=True)

    assert schema.audience_scene == "paper_group_meeting"
    assert schema.cleaning.vendor_ad_slides == [6]
    assert schema.cleaning.genre_skipped_slides == [4]
    assert schema.cleaning.closing_slide_index == 5
    assert schema.slides[4].is_genre_skipped
    assert schema.slides[6].is_vendor_ad_slide
    assert schema.slides[5].layout_type == "closing"

    sticky_shapes = {
        shape.name: shape.shape_id for shape in sticky_slide.shapes
    }
    sticky_ids = {item.shape_id for item in schema.slides[1].strip_shapes}
    assert sticky_shapes["Floating vendor note"] in sticky_ids
    assert sticky_shapes[sticky_backing.name] in sticky_ids

    picture_slot = next(
        slot for slot in schema.slides[2].slots
        if slot.shape_id == picture_slide.shapes[-1].shape_id
    )
    assert picture_slot.role == "replaceable_stock_photo"
    assert picture_slot.must_replace
    assert picture_slot.image_sha256 == sha256(picture_bytes).hexdigest()

    assert schema.navigation.axis == "left"
    assert [item.label for item in schema.navigation.items] == [
        "研究背景", "研究方法", "实验设计", "结果分析", "结论展望"
    ]
    assert schema.navigation.confidence > 0.5
    assert schema.navigation.source_slide_indices == [1, 2, 3]
    nav_slots = [
        slot for slot in schema.slides[2].slots
        if slot.role == "navigation_item"
    ]
    assert [slot.navigation_index for slot in nav_slots] == [0, 1, 2, 3, 4]
    assert all(slot.highlight_bounds_emu for slot in schema.navigation.items)


def test_profile_round_trip_is_strict_and_reusable(tmp_path):
    template = tmp_path / "template.pptx"
    _fixture(template)
    output = tmp_path / "profile.json"
    first = analyze_template(template, output, no_vlm=True)
    second = analyze_template(template, output, no_vlm=True)
    assert second == first
    assert second.slides[2].slots
    assert second.slides[2].paired_items


def test_builder_strips_notes_syncs_navigation_and_writes_speaker_notes(tmp_path):
    template = tmp_path / "template.pptx"
    _fixture(template)
    schema = analyze_template(template, tmp_path / "profile.json", no_vlm=True)
    content = schema.slides[3]
    body_slot = next(slot for slot in content.slots if slot.slot_role == "body_slot")
    labels = ["问题定义", "文献回顾", "方法框架", "实验验证", "未来工作"]
    plan = SlidePlan(
        deck_title="新论文汇报",
        navigation_labels=labels,
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=3,
            section_idx=2,
            slot_fills={body_slot.slot_id: TextFill(paragraphs=["更新后的完整研究正文。"])},
            speaker_notes="本页先说明方法框架，再解释与既有工作的差异，最后引出实验部分。",
        )],
    )
    output = tmp_path / "navigation-output.pptx"
    build_pptx(template, schema, SourceBundle(bundle_id="fixture"), plan, output)

    slide = Presentation(output).slides[0]
    texts = {shape.text for shape in slide.shapes if shape.has_text_frame}
    assert set(labels) <= texts
    assert "更新后的完整研究正文。" in texts
    assert slide.notes_slide.notes_text_frame.text.startswith("本页先说明方法框架")

    highlight = next(shape for shape in slide.shapes if shape.name == "Navigation highlight")
    expected = schema.navigation.items[2].highlight_bounds_emu
    assert (highlight.left, highlight.top, highlight.width, highlight.height) == tuple(
        int(value) for value in expected
    )

    sticky = schema.slides[1]
    sticky_body = next(slot for slot in sticky.slots if slot.slot_role == "body_slot")
    stripped_output = tmp_path / "stripped-output.pptx"
    build_pptx(
        template,
        schema,
        SourceBundle(bundle_id="fixture"),
        SlidePlan(
            deck_title="清洗验证",
            slides=[SlidePagePlan(
                page_number=1,
                template_slide_index=1,
                slot_fills={sticky_body.slot_id: TextFill(paragraphs=["保留的正文内容。"])},
            )],
        ),
        stripped_output,
    )
    names = {shape.name for shape in Presentation(stripped_output).slides[0].shapes}
    assert "Floating vendor note" not in names
