from hashlib import sha256
from io import BytesIO
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.serialized import serialize_part_xml
from pptx.oxml import parse_xml
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.util import Inches

from src.models import SlidePagePlan, SlidePlan, SourceBundle, TemplateSchema, TemplateSlideSchema
from src.pptx_builder import build_pptx, replace_picture


def test_slide_links_from_layout_and_master_leave_no_orphan_template_pages(tmp_path):
    prs = Presentation()
    layout = prs.slide_layouts[0]
    omitted = prs.slides.add_slide(layout)
    selected = prs.slides.add_slide(layout)
    layout.shapes[0].click_action.target_slide = omitted
    layout.slide_master.shapes[0].click_action.target_slide = selected

    custom_shows = OxmlElement("p:custShowLst")
    show = OxmlElement("p:custShow")
    show.set("name", "Omitted")
    show.set("id", "17")
    members = OxmlElement("p:sldLst")
    member = OxmlElement("p:sld")
    member.set(qn("r:id"), prs.slides._sldIdLst[0].rId)
    members.append(member)
    show.append(members)
    custom_shows.append(show)
    prs._element.insert_element_before(custom_shows, "p:defaultTextStyle", "p:extLst")
    props = prs.part.part_related_by(RT.PRES_PROPS)
    props_xml = parse_xml(props.blob)
    display = OxmlElement("p:showPr")
    selector = OxmlElement("p:custShow")
    selector.set("id", "17")
    display.append(selector)
    props_xml.insert(0, display)
    props.blob = serialize_part_xml(props_xml)

    template = tmp_path / "template.pptx"
    prs.save(template)
    schema = TemplateSchema(
        template_name=template.name,
        template_sha256=sha256(template.read_bytes()).hexdigest(),
        slide_width_emu=prs.slide_width,
        slide_height_emu=prs.slide_height,
        slides=[TemplateSlideSchema(template_slide_index=1, layout_type="title", semantic_role="封面")],
    )
    plan = SlidePlan(deck_title="Deck", slides=[SlidePagePlan(page_number=1, template_slide_index=1)])
    output = build_pptx(template, schema, SourceBundle(bundle_id="test"), plan, tmp_path / "output.pptx")

    generated = Presentation(output)
    slide = generated.slides[0]
    assert slide.slide_layout.shapes[0].click_action.target_slide is None
    assert slide.slide_layout.slide_master.shapes[0].click_action.target_slide is slide
    assert generated._element.find(qn("p:custShowLst")) is None
    props = generated.part.part_related_by(RT.PRES_PROPS)
    assert parse_xml(props.blob).find(f"{qn('p:showPr')}/{qn('p:sldAll')}") is not None

    resaved = tmp_path / "resaved.pptx"
    generated.save(resaved)
    for path in (output, resaved):
        with ZipFile(path) as package:
            slide_parts = [name for name in package.namelist() if name.startswith("ppt/slides/slide")]
            assert len(slide_parts) == 1


def test_cover_preserves_mask_while_contain_shows_uncropped_picture(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    source = BytesIO()
    Image.new("RGB", (300, 200), "blue").save(source, format="PNG")
    shapes = slide.shapes
    original = shapes.add_picture(source, 0, 0, Inches(4), Inches(3))
    original.auto_shape_type = MSO_AUTO_SHAPE_TYPE.OVAL
    picture = tmp_path / "picture.png"
    Image.new("RGB", (900, 300), "white").save(picture)
    replace_picture(original, picture, "cover")
    assert shapes[0].auto_shape_type == MSO_AUTO_SHAPE_TYPE.OVAL

    replace_picture(shapes[0], picture, "contain")
    assert shapes[0].auto_shape_type == MSO_AUTO_SHAPE_TYPE.RECTANGLE
    assert shapes[0].width / shapes[0].height == 3
