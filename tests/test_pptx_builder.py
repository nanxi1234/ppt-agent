from hashlib import md5, sha256
from io import BytesIO
from posixpath import dirname, join, normpath
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from src.models import (
    ImageAsset, ImageFill, SlidePagePlan, SlidePlan, SourceBundle, TableFill,
    ShapeAddress, TemplateSchema, TemplateSlideSchema, TemplateSlot, TextFill,
)
from src.pptx_builder import build_pptx, fill_table, find_shape_by_path


def picture_file(width, height, color):
    buffer = BytesIO()
    Image.new("RGB", (width, height), color=color).save(buffer, "PNG")
    buffer.seek(0)
    return buffer


def test_group_path_resolution_tries_duplicate_group_ids():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    first_outer = slide.shapes.add_group_shape()
    first_inner = first_outer.shapes.add_group_shape()
    first_inner.shapes.add_textbox(0, 0, Inches(1), Inches(1)).text_frame.text = "错误分支"

    second_outer = slide.shapes.add_group_shape()
    second_inner = second_outer.shapes.add_group_shape()
    target = second_inner.shapes.add_textbox(0, 0, Inches(1), Inches(1))
    target.text_frame.text = "目标形状"

    for source, duplicate in ((first_outer, second_outer), (first_inner, second_inner)):
        duplicate_id = source.shape_id
        duplicate._element.xpath("./p:nvGrpSpPr/p:cNvPr")[0].set("id", str(duplicate_id))

    found = find_shape_by_path(
        slide,
        [first_outer.shape_id, first_inner.shape_id],
        target.shape_id,
    )
    assert found.text_frame.text == "目标形状"


def test_cleanup_never_removes_a_protected_template_slot(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    box = slide.shapes.add_textbox(0, 0, Inches(4), Inches(1))
    box.text_frame.text = "模板样例"
    template = tmp_path / "template.pptx"
    deck.save(template)

    address = ShapeAddress(shape_id=box.shape_id)
    slot = TemplateSlot(
        slot_id="body",
        shape_id=box.shape_id,
        slot_type="text",
        role="body_slot",
    )
    schema = TemplateSchema(
        template_name=template.name,
        template_sha256=sha256(template.read_bytes()).hexdigest(),
        slide_width_emu=deck.slide_width,
        slide_height_emu=deck.slide_height,
        slides=[TemplateSlideSchema(
            template_slide_index=0,
            layout_type="one_column",
            semantic_role="正文",
            slots=[slot],
            omitted_samples=[address],
            strip_shapes=[address],
        )],
    )
    plan = SlidePlan(
        deck_title="保留槽位",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            slot_fills={"body": TextFill(paragraphs=["应保留的正文"])},
        )],
    )
    output = tmp_path / "output.pptx"
    build_pptx(template, schema, SourceBundle(bundle_id="fixture"), plan, output)
    assert Presentation(output).slides[0].shapes[0].text_frame.text == "应保留的正文"


def test_filled_native_table_discards_only_unused_plain_rows():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    frame = slide.shapes.add_table(5, 2, 0, 0, Inches(4), Inches(3))
    table = frame.table
    table.cell(0, 0).fill.solid()
    table.cell(0, 0).fill.fore_color.rgb = RGBColor.from_string("17365D")
    original_height = frame.height
    fill_table(table, ["组别", "结果"], [["观察组", "25%"]])
    assert len(table.rows) == 2 and frame.height < original_height
    assert table.cell(0, 0).fill.fore_color.rgb == RGBColor.from_string("17365D")
    assert table.cell(1, 1).text == "25%"

    merged = slide.shapes.add_table(5, 2, 0, 0, Inches(4), Inches(3)).table
    merged.cell(0, 0).merge(merged.cell(2, 0))
    fill_table(merged, ["组别", "结果"], [["观察组", "25%"]])
    assert len(merged.rows) == 5 and merged.cell(0, 0).span_height == 3


def formatted(paragraph, text):
    paragraph.level = 1
    paragraph.space_after = Pt(6)
    bullet = OxmlElement("a:buChar")
    bullet.set("char", "•")
    paragraph._p.get_or_add_pPr().append(bullet)
    run = paragraph.add_run()
    run.text = text
    run.font.name = "Noto Sans CJK SC"
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string("126B92")
    paragraph.add_run().text = "样例后缀"
    return run


def test_clone_styles_groups_relationships_and_native_shapes(tmp_path):
    prs = Presentation()
    first, second, third = [prs.slides.add_slide(prs.slide_layouts[6]) for _ in range(3)]
    first.notes_slide.notes_text_frame.paragraphs[0].add_run().text = "样板备注"
    first._element.set("showMasterSp", "0")
    first.background.fill.solid()
    first.background.fill.fore_color.rgb = RGBColor.from_string("E5F0AB")

    outer = first.shapes.add_group_shape()
    inner = outer.shapes.add_group_shape()
    box = inner.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(2))
    first_run = formatted(box.text_frame.paragraphs[0], "模板第一段")
    first_run.hyperlink.address = "https://example.com/first"
    formatted(box.text_frame.add_paragraph(), "模板第二段")
    pic = inner.shapes.add_picture(picture_file(400, 300, "white"), Inches(1), Inches(3), Inches(4), Inches(3))
    after = inner.shapes.add_textbox(Inches(6), Inches(4), Inches(1), Inches(1))
    after.text_frame.paragraphs[0].add_run().text = "固定"

    table_frame = second.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(7), Inches(2))
    cell = table_frame.table.cell(1, 0)
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string("ABCDEF")
    formatted(cell.text_frame.paragraphs[0], "模板行")
    data = CategoryChartData()
    data.categories = ["Q3", "Q4"]
    data.add_series("保留的原生图表", [4, 8])
    second.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(3), Inches(4), Inches(3), data)

    jump = third.shapes.add_shape(1, Inches(2), Inches(2), Inches(2), Inches(1))
    jump.click_action.target_slide = first
    custom_shows = OxmlElement("p:custShowLst")
    custom_show = OxmlElement("p:custShow")
    custom_show.set("name", "示例放映")
    custom_show.set("id", "1")
    members = OxmlElement("p:sldLst")
    for original_slide in list(prs.slides._sldIdLst):
        member = OxmlElement("p:sld")
        member.set(qn("r:id"), original_slide.rId)
        members.append(member)
    custom_show.append(members)
    custom_shows.append(custom_show)
    prs._element.insert_element_before(custom_shows, 'p:defaultTextStyle', 'p:extLst')
    template = tmp_path / "template.pptx"
    prs.save(template)
    original = template.read_bytes()
    path = [outer.shape_id, inner.shape_id]
    slots = [
        TemplateSlot(slot_id="body", slot_type="text", role="body", shape_id=box.shape_id, group_path=path),
        TemplateSlot(slot_id="photo", slot_type="image", role="visual", shape_id=pic.shape_id, group_path=path),
    ]
    table_slot = TemplateSlot(slot_id="table", slot_type="table", role="metrics", shape_id=table_frame.shape_id)
    schema = TemplateSchema(
        template_name=template.name, template_sha256=sha256(original).hexdigest(),
        slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height,
        slides=[
            TemplateSlideSchema(template_slide_index=0, layout_type="group", semantic_role="示例", slots=slots),
            TemplateSlideSchema(template_slide_index=1, layout_type="table", semantic_role="指标", slots=[table_slot]),
            TemplateSlideSchema(template_slide_index=2, layout_type="static", semantic_role="跳转"),
        ],
    )
    asset = tmp_path / "wide.png"
    asset.write_bytes(picture_file(600, 200, "blue").getvalue())
    bundle = SourceBundle(bundle_id="fixture", images=[ImageAsset(
        image_id="wide", source_id="img", local_path=str(asset),
        md5=md5(asset.read_bytes()).hexdigest(), width=600, height=200, aspect_ratio=3,
    )])
    pages = SlidePlan(deck_title="新文档", slides=[
        SlidePagePlan(page_number=1, template_slide_index=2),
        SlidePagePlan(page_number=2, template_slide_index=0, slot_fills={
            "body": TextFill(paragraphs=["一", "二", "三"]),
            "photo": ImageFill(image_id="wide"),
        }),
        SlidePagePlan(page_number=3, template_slide_index=1, slot_fills={
            "table": TableFill(headers=["列 A", "列 B", "应截断"], rows=[["1", "2"], ["3", "4"]]),
        }),
        SlidePagePlan(page_number=4, template_slide_index=0, slot_fills={
            "body": TextFill(paragraphs=["仅一段"]),
            "photo": ImageFill(image_id="wide", fit_mode="cover"),
        }),
    ])
    output = tmp_path / "output.pptx"
    build_pptx(template, schema, bundle, pages, output)
    assert template.read_bytes() == original
    generated = Presentation(output)
    assert len(generated.slides) == 4
    slide_rels = {entry.rId for entry in generated.slides._sldIdLst}
    assert set(generated._element.xpath("./p:custShowLst//p:sld/@r:id")).issubset(slide_rels)
    assert generated.slides[0].shapes[0].click_action.target_slide.part == generated.slides[1].part
    slide = generated.slides[1]
    assert slide._element.get("showMasterSp") == "0"
    assert slide.background.fill.fore_color.rgb == RGBColor.from_string("E5F0AB")
    assert not slide.has_notes_slide
    changed = find_shape_by_path(slide, path, box.shape_id)
    assert changed.text_frame.text == "一\n二\n三"
    for paragraph in changed.text_frame.paragraphs:
        run = paragraph.runs[0]
        assert run.font.name == "Noto Sans CJK SC"
        assert run.font.size == Pt(18)
        assert run.font.bold is True
        assert run.font.color.rgb == RGBColor.from_string("126B92")
        assert paragraph.level == 1
        assert paragraph.space_after == Pt(6)
        assert paragraph._p.xpath("./a:pPr/a:buChar")[0].get("char") == "•"
    assert changed.text_frame.paragraphs[0].runs[0].hyperlink.address == "https://example.com/first"
    assert len(find_shape_by_path(generated.slides[3], path, box.shape_id).text_frame.paragraphs) == 1

    group = find_shape_by_path(slide, [outer.shape_id], inner.shape_id)
    contained = group.shapes[1]
    assert group.shapes[2].shape_id == after.shape_id
    assert abs(contained.width / contained.height - 3) < 0.0001
    assert abs((contained.top + contained.height / 2) - (pic.top + pic.height / 2)) < 1
    assert contained.left == pic.left
    covered = find_shape_by_path(generated.slides[3], [outer.shape_id], inner.shape_id).shapes[1]
    assert (covered.left, covered.top, covered.width, covered.height) == (pic.left, pic.top, pic.width, pic.height)
    with Image.open(BytesIO(covered.image.blob)) as crop:
        assert abs(crop.width / crop.height - pic.width / pic.height) < 0.01

    table = generated.slides[2].shapes[0].table
    assert len(table.rows) == 3
    assert len(table.columns) == 2
    assert table.cell(2, 0).text == "3"
    assert table.cell(2, 0).fill.fore_color.rgb == RGBColor.from_string("ABCDEF")
    assert table.cell(2, 0).text_frame.paragraphs[0].runs[0].font.bold
    assert generated.slides[2].shapes[1].chart.series[0].values == (4, 8)
    with ZipFile(output) as archive:
        document_entries = archive.namelist()
        assert len(document_entries) == len(set(document_entries))
        assert not any(name.startswith("ppt/notesSlides/notesSlide") for name in document_entries)
        entries = set(document_entries)
        for name in entries:
            if not name.endswith(".rels"):
                continue
            root = etree.fromstring(archive.read(name))
            for rel in root:
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                resolved = normpath(join(dirname(dirname(name)), target)).lstrip("/")
                assert resolved in entries, (name, target)


def test_empty_text_frame_reuses_default_run_style_and_keeps_one_paragraph():
    from src.pptx_builder import replace_text

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    textbox = slide.shapes.add_textbox(0, 0, Inches(2), Inches(2))
    frame = textbox.text_frame
    frame.paragraphs[0].font.name = "Arial"
    frame.paragraphs[0].font.size = Pt(15)
    replace_text(frame, ["测试", "第二行"])
    assert [p.runs[0].font.name for p in frame.paragraphs] == ["Arial", "Arial"]
    assert [p.runs[0].font.size for p in frame.paragraphs] == [Pt(15), Pt(15)]
    replace_text(frame, [])
    assert len(frame.paragraphs) == 1
    assert frame.text == ""
