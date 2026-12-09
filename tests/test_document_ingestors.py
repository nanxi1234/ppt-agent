from io import BytesIO
from unittest.mock import Mock

import pymupdf
from docx import Document
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from src.ingestors import IngestionRouter
from src.ingestors.pdf_ingestor import _figure_cluster
from src.models import MediaUnderstanding


def png():
    buffer = BytesIO()
    Image.new("RGB", (460, 240), "#567899").save(buffer, format="PNG")
    return buffer.getvalue()


def test_pdf_extracts_text_tables_and_calls_vlm_for_scanned_page(tmp_path):
    source = tmp_path / "report.pdf"
    with pymupdf.open() as document:
        page = document.new_page()
        page.insert_text((30, 50), "Q4 report contains measurable results for several regions.")
        for row_index, row in enumerate([("Region", "Value"), ("North", "120"), ("South", "225")]):
            for col_index, text in enumerate(row):
                x, y = 30 + 90 * col_index, 90 + 25 * row_index
                page.draw_rect(pymupdf.Rect(x, y, x + 90, y + 25))
                page.insert_text((x + 6, y + 16), text)
        scan = document.new_page()
        scan.insert_image(pymupdf.Rect(20, 40, 480, 280), stream=png())
        document.save(source)

    client = Mock()
    client.available.return_value = True
    client.complete.return_value = MediaUnderstanding(
        content_markdown="地区营收 1450 万，同比增长 18.4%。",
        caption="扫描的区域营收表",
        vlm_description="单页营收表格",
    )
    bundle = IngestionRouter(client).ingest([str(source)], tmp_path / "assets")

    assert len(bundle.sections) == 2
    assert "measurable results" in bundle.sections[0].content_markdown
    assert bundle.tables[0].headers == ["Region", "Value"]
    assert bundle.tables[0].rows == [["North", "120"], ["South", "225"]]
    assert bundle.sections[0].related_table_ids == [bundle.tables[0].table_id]
    assert "18.4%" in bundle.sections[1].content_markdown
    assert bundle.sections[1].related_image_ids == [bundle.images[0].image_id]
    assert bundle.images[0].caption == "扫描的区域营收表"
    client.complete.assert_called_once()
    assert client.complete.call_args.kwargs["kind"] == "vlm"
    assert client.complete.call_args.kwargs["image"].startswith(b"\x89PNG\r\n\x1a\n")


def test_pdf_crops_vector_figure_using_caption_anchor(tmp_path):
    source = tmp_path / "vector-figure.pdf"
    with pymupdf.open() as document:
        page = document.new_page()
        page.insert_text((40, 40), "The report explains the complete evidence workflow.")
        page.draw_rect(pymupdf.Rect(80, 80, 500, 290), color=(0.1, 0.3, 0.7), width=2)
        page.draw_line((100, 250), (480, 250), color=(0.2, 0.5, 0.9), width=3)
        page.insert_text((80, 320), "Figure 1. Cross-modal evidence workflow")
        document.save(source)

    client = Mock()
    client.available.return_value = False
    bundle = IngestionRouter(client).ingest([str(source)], tmp_path / "assets")

    assert len(bundle.images) == 1
    assert bundle.images[0].caption.startswith("Figure 1.")
    assert bundle.images[0].width > 300
    assert bundle.sections[0].related_image_ids == [bundle.images[0].image_id]


def test_pdf_figure_cluster_does_not_union_distant_vector_graphics():
    page = pymupdf.Rect(0, 0, 600, 800)
    candidates = [
        pymupdf.Rect(80, 260, 280, 360),
        pymupdf.Rect(300, 260, 520, 360),
        pymupdf.Rect(80, 80, 520, 180),
    ]
    cluster = _figure_cluster(candidates, page)
    assert len(cluster) == 2
    assert all(rect.y0 >= 260 for rect in cluster)


def test_docx_keeps_heading_table_paragraph_order_and_image_links(tmp_path):
    source = tmp_path / "report.docx"
    doc = Document()
    doc.add_heading("主要指标", level=1)
    doc.add_paragraph("前置正文")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "季度"
    table.cell(0, 1).text = "营收"
    table.cell(1, 0).text = "Q4"
    table.cell(1, 1).text = "1450 万"
    doc.add_picture(BytesIO(png()))
    doc.add_paragraph("后续说明")
    doc.add_heading("附录", level=2)
    doc.add_paragraph("其他资料")
    doc.save(source)

    bundle = IngestionRouter(Mock()).ingest([str(source)], tmp_path / "assets")
    assert [section.title for section in bundle.sections] == ["主要指标", "附录"]
    main = bundle.sections[0]
    assert main.content_markdown.index("前置正文") < main.content_markdown.index("[表格")
    assert main.content_markdown.index("[表格") < main.content_markdown.index("[图片")
    assert main.content_markdown.index("[图片") < main.content_markdown.index("后续说明")
    assert main.related_table_ids == [bundle.tables[0].table_id]
    assert main.related_image_ids == [bundle.images[0].image_id]
    assert bundle.tables[0].rows == [["Q4", "1450 万"]]
    assert not bundle.sections[1].related_image_ids


def test_pptx_extracts_nested_native_shapes_and_speaker_notes(tmp_path):
    source = tmp_path / "legacy.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text_frame.paragraphs[0].add_run().text = "去年结果"
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text_frame.paragraphs[0].add_run().text = "分组正文"
    group.shapes.add_picture(BytesIO(png()), 0, Inches(2), Inches(4))
    table = slide.shapes.add_table(2, 1, 0, Inches(5), Inches(4), Inches(1)).table
    table.cell(0, 0).text_frame.paragraphs[0].add_run().text = "核算时间"
    table.cell(1, 0).text_frame.paragraphs[0].add_run().text = "2026-12-05"
    slide.notes_slide.notes_text_frame.paragraphs[0].add_run().text = "口头补充 18.4%"
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(source)

    client = Mock()
    client.available.return_value = False
    bundle = IngestionRouter(client).ingest([str(source)], tmp_path / "assets")
    assert len(bundle.sections) == 2
    assert "第 1 页" in bundle.sections[0].title and "去年结果" in bundle.sections[0].title
    assert "第 2 页" in bundle.sections[1].title
    assert "分组正文" in bundle.sections[0].content_markdown
    assert "演讲者备注\n口头补充 18.4%" in bundle.sections[0].content_markdown
    assert bundle.sections[0].related_image_ids == [bundle.images[0].image_id]
    assert bundle.sections[0].related_table_ids == [bundle.tables[0].table_id]
    assert bundle.tables[0].rows == [["2026-12-05"]]


def test_pptx_preserves_parallel_studies_inline_tables_and_figure_provenance(tmp_path):
    source = tmp_path / "comparison.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text_frame.paragraphs[0].add_run().text = "独立试验结果"
    right = slide.shapes.add_textbox(Inches(6), Inches(1.9), Inches(3), Inches(.4))
    right.text_frame.paragraphs[0].add_run().text = "右侧研究 GLOW，12个月 58%"
    left = slide.shapes.add_textbox(Inches(.5), Inches(1.9), Inches(3), Inches(.4))
    left.text_frame.paragraphs[0].add_run().text = "左侧研究 SPOTLIGHT，12个月 67%"
    right_table = slide.shapes.add_table(2, 2, Inches(6), Inches(2.6), Inches(3), Inches(1)).table
    right_table.first_row = False
    left_table = slide.shapes.add_table(2, 2, Inches(.5), Inches(2.6), Inches(3), Inches(1)).table
    for table, matrix in ((right_table, [["PR", "16(66.7)"], ["SD", "5(20.8)"]]),
                          (left_table, [["终点", "月"], ["中位OS", "18.2"]])):
        for row, values in enumerate(matrix):
            for col, value in enumerate(values):
                table.cell(row, col).text_frame.paragraphs[0].add_run().text = value
    slide.shapes.add_picture(BytesIO(png()), Inches(6), Inches(4), Inches(3))
    prs.save(source)

    client = Mock()
    client.available.return_value = True
    client.complete.return_value = MediaUnderstanding(content_markdown="曲线横轴为月，图例为观察组和对照组。")
    bundle = IngestionRouter(client).ingest([str(source)], tmp_path / "assets")
    text = bundle.sections[0].content_markdown
    left_text, right_text = text.split("### 右栏")
    assert "SPOTLIGHT" in left_text and "67%" in left_text and "GLOW" not in left_text
    assert "GLOW" in right_text and "58%" in right_text and "SPOTLIGHT" not in right_text
    assert bundle.tables[0].headers == [] and bundle.tables[0].rows[0] == ["PR", "16(66.7)"]
    assert "右栏" in bundle.tables[0].title and "左栏" in bundle.tables[1].title
    assert "曲线横轴" in bundle.images[0].visual_context
    assert "曲线横轴" not in text
    client.complete.assert_called_once()
