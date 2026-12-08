from io import BytesIO
from unittest.mock import Mock

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from src.models import SlidePagePlan, SlidePlan, SourceBundle, TemplateSlideSchema, TemplateSlot, TextFill
from src.pptx_builder import build_pptx
from src.template_analyzer import analyze_template


def test_offline_analysis_retains_body_and_classifies_native_chart_read_only(tmp_path):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    body = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(4), Inches(3))
    body.name = "Content body"
    body.text_frame.paragraphs[0].add_run().text = "列出区域营收的主要变化及相关指标"

    footer = slide.shapes.add_textbox(Inches(1), Inches(7.12), Inches(7), Inches(0.24))
    footer.name = "Footer"
    footer_run = footer.text_frame.paragraphs[0].add_run()
    footer_run.text = "仅供内部使用 · 2026"
    footer_run.font.size = Pt(9)

    logo_bytes = BytesIO()
    Image.new("RGB", (200, 160), "#234970").save(logo_bytes, "PNG")
    logo_bytes.seek(0)
    logo = slide.shapes.add_picture(logo_bytes, Inches(9.1), Inches(0.18), width=Inches(0.6))
    logo.name = "Corporate Logo"

    data = CategoryChartData()
    data.categories = ["2025", "2026"]
    data.add_series("营收", [120, 145])
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5), Inches(1.3), Inches(4), Inches(3), data
    )

    template = tmp_path / "template.pptx"
    presentation.save(template)
    schema = analyze_template(template, tmp_path / "template_schema.json", no_vlm=True)

    analyzed = schema.slides[0]
    assert analyzed.usable
    assert analyzed.read_only_elements == ["chart"]
    slots = {slot.shape_id: slot for slot in analyzed.slots}
    assert slots[body.shape_id].slot_type == "text"
    assert {footer.shape_id, logo.shape_id, chart.shape_id}.isdisjoint(slots)

    image_bytes = BytesIO()
    Image.new("RGB", (400, 220), "#ddeeff").save(image_bytes, "PNG")
    sample = slide.shapes.add_picture(image_bytes, Inches(5), Inches(1.3), width=Inches(4))
    data_table = slide.shapes.add_table(3, 2, Inches(5), Inches(1.3), Inches(4), Inches(2))
    data_table.table.cell(0, 0).text = "模板旧组别"
    axis = slide.shapes.add_textbox(Inches(5), Inches(1.3), Inches(1), Inches(0.12))
    axis.text_frame.text = "旧研究图例"
    presentation.save(template)
    tagged = analyze_template(template, tmp_path / "template_schema.json", no_vlm=True)
    key = next(slot.slot_id for slot in tagged.slides[0].slots if slot.shape_id == body.shape_id)
    plan = SlidePlan(deck_title="报告", slides=[SlidePagePlan(
        page_number=1, template_slide_index=0, slot_fills={key: TextFill(paragraphs=["来自资料的正文"])},
    )])
    output = tmp_path / "clean-output.pptx"
    build_pptx(template, tagged, SourceBundle(bundle_id="example"), plan, output)
    rendered = Presentation(output).slides[0]
    visible_ids = {shape.shape_id for shape in rendered.shapes}
    assert {logo.shape_id, footer.shape_id, body.shape_id} <= visible_ids
    assert {chart.shape_id, sample.shape_id, data_table.shape_id, axis.shape_id}.isdisjoint(visible_ids)


def test_slide_specific_citations_and_glossaries_survive_vlm_omissions(tmp_path, monkeypatch):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])

    def add_text(name, top, text, size=9):
        shape = slide.shapes.add_textbox(Inches(1), Inches(top), Inches(8), Inches(0.18))
        shape.name = name
        run = shape.text_frame.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(size)
        return shape

    body = add_text("Main content", 1.3, "主内容区域中的样板提示", size=24)
    body.height = Inches(0.7)
    citation = add_text("TextBox 16", 6.95, "16. Sample DA et al. Qual Life Res. 2006;15:411-423.")
    glossary = add_text("TextBox 32", 7.16, "Q-TWiST，无症状时间；T-DXd，药物简称；RAM，研究组缩写。")
    ordinary = add_text("TextBox 50", 7.28, "合作方与会议信息 · 2026")
    copyright_notice = add_text("Copyright", 7.34, "© 2026 Example Group. All rights reserved.")

    template = tmp_path / "footnotes.pptx"
    output = tmp_path / "schema.json"
    presentation.save(template)

    rules = analyze_template(template, output, no_vlm=True)
    slots = {slot.shape_id: slot for slot in rules.slides[0].slots}
    assert slots[citation.shape_id].role == "citation"
    assert slots[glossary.shape_id].role == "glossary"
    assert ordinary.shape_id not in slots
    assert copyright_notice.shape_id not in slots

    model = Mock()
    model.available.return_value = True
    model.complete.return_value = TemplateSlideSchema(
        template_slide_index=0, layout_type="one_column", semantic_role="正文",
        slots=[
            slots[body.shape_id],
            TemplateSlot(
                slot_id=f"s0_{copyright_notice.shape_id}", slot_type="text", role="body",
                shape_id=copyright_notice.shape_id,
            ),
        ],
    )
    monkeypatch.setattr("src.template_analyzer.render_slides", lambda _: [b"page"])
    tagged = analyze_template(template, output, client=model, force=True)
    assert {slot.shape_id: slot.role for slot in tagged.slides[0].slots} == {
        body.shape_id: slots[body.shape_id].role,
        citation.shape_id: "citation",
        glossary.shape_id: "glossary",
    }
    new_plan = SlidePlan(deck_title="New", slides=[SlidePagePlan(
        page_number=1, template_slide_index=0,
        slot_fills={slots[body.shape_id].slot_id: TextFill(paragraphs=["新的正文"])},
    )])
    generated = tmp_path / "result.pptx"
    build_pptx(template, tagged, SourceBundle(bundle_id="fixture"), new_plan, generated)
    texts = {shape.shape_id: shape.text for shape in Presentation(generated).slides[0].shapes}
    assert texts[body.shape_id] == "新的正文"
    assert texts[citation.shape_id] == texts[glossary.shape_id] == ""
    assert texts[ordinary.shape_id] == ordinary.text
    assert texts[copyright_notice.shape_id] == copyright_notice.text
