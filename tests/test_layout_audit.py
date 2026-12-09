from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

from src.layout_audit import audit_pptx_layout
from src.models import SlidePagePlan, TemplateSlideSchema, TemplateSlot, TextFill
from src.planner import _cut, _trim_redundant_continuations
from src.pptx_geometry import rotated_bounds, walk_slide_shapes
from src.text_overflow import place_text_overflow


def test_rotated_bounds_and_grouped_shapes():
    # 90-degree rotation swaps width and height around center
    rx, ry, rw, rh = rotated_bounds((100, 100, 400, 100), 90.0)
    assert (rw, rh) == (100, 400)
    assert (rx, ry) == (250, -50)

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.text_frame.text = "旋转标签"
    tb.rotation = 90.0
    shapes = list(walk_slide_shapes(slide.shapes))
    assert len(shapes) == 1
    _, _, bounds = shapes[0]
    # Width and height should be swapped after 90-degree rotation
    assert abs(bounds[2] - int(Inches(1))) < 500
    assert abs(bounds[3] - int(Inches(4))) < 500


def test_table_wrapping_footer_intrusion_and_text_graphic_collision(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Branded footer at bottom
    footer = slide.shapes.add_textbox(Inches(0.5), Inches(6.95), Inches(9), Inches(0.3))
    footer.name = "Brand Footer"
    f_run = footer.text_frame.paragraphs[0].add_run()
    f_run.text = "© 2026 临床研究品牌页脚"
    f_run.font.size = Pt(9)

    # Table starting near lower half whose wrapped rows push into the footer
    tbl_shape = slide.shapes.add_table(5, 2, Inches(0.5), Inches(4.8), Inches(4.2), Inches(1.5))
    for r in range(5):
        cell0 = tbl_shape.table.cell(r, 0)
        cell1 = tbl_shape.table.cell(r, 1)
        cell0.text = f"研究指标第 {r + 1} 项"
        cell1.text = "这是一段较长的多行临床终点说明与置信区间详细数据，触发自动换行导致表格实际高度显著增加。"
        for cell in (cell0, cell1):
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(12)

    # Textbox colliding with an embedded picture
    img_buf = BytesIO()
    Image.new("RGB", (300, 200), "#336699").save(img_buf, "PNG")
    img_buf.seek(0)
    slide.shapes.add_picture(img_buf, Inches(5.2), Inches(1.2), width=Inches(4.0), height=Inches(2.5))

    overlap_tb = slide.shapes.add_textbox(Inches(5.5), Inches(1.5), Inches(3.5), Inches(1.5))
    overlap_tb.text_frame.text = "这段正文直接叠放在图片上方，遮挡了关键曲线图例。"

    out = tmp_path / "layout_issues.pptx"
    prs.save(out)

    issues = audit_pptx_layout(out)
    issue_types = {issue.issue_type for issue in issues}
    assert "table_footer_intrusion" in issue_types
    assert "text_graphic_collision" in issue_types


def test_clean_slide_passes_layout_audit(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(8.8), Inches(0.6))
    title.text_frame.text = "干净版式示例"
    body = slide.shapes.add_textbox(Inches(0.6), Inches(1.3), Inches(4.0), Inches(3.0))
    body.text_frame.text = "左栏核心结论。"
    tbl = slide.shapes.add_table(2, 2, Inches(5.0), Inches(1.3), Inches(4.2), Inches(1.2))
    tbl.table.cell(0, 0).text = "指标"
    tbl.table.cell(0, 1).text = "数值"
    tbl.table.cell(1, 0).text = "mOS"
    tbl.table.cell(1, 1).text = "18.2月"
    footer = slide.shapes.add_textbox(Inches(0.6), Inches(7.0), Inches(8.8), Inches(0.25))
    footer.name = "Footer"
    r = footer.text_frame.paragraphs[0].add_run()
    r.text = "© 2026 示例品牌"
    r.font.size = Pt(9)

    out = tmp_path / "clean.pptx"
    prs.save(out)
    assert audit_pptx_layout(out) == []


def test_header_logo_and_navigation_label_are_template_chrome(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    nav = slide.shapes.add_textbox(Inches(0.2), Inches(0.05), Inches(1.6), Inches(0.35))
    nav.text_frame.text = "UNIVERSITY"
    image = BytesIO()
    Image.new("RGB", (120, 120), "#224466").save(image, "PNG")
    image.seek(0)
    slide.shapes.add_picture(image, Inches(0.15), Inches(0.08), width=Inches(0.3), height=Inches(0.3))
    out = tmp_path / "header-chrome.pptx"
    prs.save(out)
    assert audit_pptx_layout(out) == []


def test_continuation_title_never_vanishes_and_orphan_number_page_is_trimmed():
    title_slot = TemplateSlot(
        slot_id="title", shape_id=1, slot_type="text", role="slide_title", max_chars=10, max_bullets=1,
    )
    body_slot = TemplateSlot(
        slot_id="body", shape_id=2, slot_type="text", role="body", max_chars=14, max_bullets=1,
    )
    layout = TemplateSlideSchema(
        template_slide_index=0, layout_type="one_column", semantic_role="正文", slots=[title_slot, body_slot],
    )
    initial = SlidePagePlan(page_number=1, template_slide_index=0, slot_fills={"title": TextFill(paragraphs=["临床研究总览"])})
    overflow = TextFill(paragraphs=["第一段完整观点说明。", "第二段完整观点说明。", "第三段完整观点说明。"])
    pages = place_text_overflow(initial, layout, [layout], [("body", overflow)], "临床研究总览与长期随访结果", cut=_cut)
    assert len(pages) == 3
    # Every continuation page must have a recognizable continuation title ending with 续
    assert "续" in pages[1].slot_fills["title"].paragraphs[0]
    assert "续2" in pages[2].slot_fills["title"].paragraphs[0]

    # Bare orphan number on a continuation slide is trimmed
    orphan_page = SlidePagePlan(
        page_number=2,
        template_slide_index=0,
        slot_fills={"title": TextFill(paragraphs=["总览（续）"]), "body": TextFill(paragraphs=["18.2%"])},
    )
    kept = _trim_redundant_continuations([pages[0], orphan_page], [layout])
    assert len(kept) == 1
