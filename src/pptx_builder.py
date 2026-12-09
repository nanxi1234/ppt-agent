"""Build editable slides by cloning and editing the user's OOXML package."""

import re
from collections.abc import Sequence
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.serialized import serialize_part_xml
from pptx.oxml import parse_xml
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.oxml.shapes.picture import CT_Picture
from pptx.parts.slide import SlidePart
from pptx.shapes.group import GroupShape
from pptx.util import Emu, Pt

from core.diagram_compiler import compile_diagram
from core.icon_service import inject_icon_into_slide
from core.svg_slot_injector import SVGInjectionError, inject_svg_into_slide_slot

from .layout_audit import estimate_table_rendered_bounds
from .models import FitMode, ImageFill, SlidePlan, SourceBundle, TableFill, TemplateSchema, TextFill
from .pptx_geometry import walk_slide_shapes

_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_P14_NS = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"


def _relationship_attributes(element):
    for node in element.iter():
        for attribute, value in node.attrib.items():
            if attribute.startswith(_REL_NS):
                yield node, attribute, value


def clone_slide(prs, source_slide):
    """Copy the complete slide root and relationships within one package."""
    package = prs.part.package
    if source_slide.part.package is not package:
        raise ValueError("只能在同一份演示文稿中克隆幻灯片")

    slide_xml = deepcopy(source_slide._element)
    partname = package.next_partname("/ppt/slides/slide%d.xml")
    clone = SlidePart(partname, source_slide.part.content_type, package, slide_xml)
    old_to_new = {}
    for relationship in source_slide.part.rels.values():
        if relationship.reltype == RT.NOTES_SLIDE:
            old_to_new[relationship.rId] = None
            continue
        if relationship.is_external:
            target = relationship.target_ref
        else:
            target = relationship.target_part
            if target is source_slide.part:
                target = clone
        old_to_new[relationship.rId] = clone.rels._add_relationship(
            relationship.reltype, target, relationship.is_external,
        )
    for node, attribute, old_id in _relationship_attributes(slide_xml):
        if old_id in old_to_new:
            new_id = old_to_new[old_id]
            if new_id is None:
                del node.attrib[attribute]
            else:
                node.set(attribute, new_id)
    r_id = prs.part.relate_to(clone, RT.SLIDE)
    prs.slides._sldIdLst.add_sldId(r_id)
    return clone.slide


def find_shape_by_path(slide, group_path: Sequence[int], shape_id: int):
    """Resolve a shape id from a slide by following its containing groups."""
    def find_in_groups(shapes, depth):
        if depth == len(group_path):
            return next((shape for shape in shapes if shape.shape_id == shape_id), None)
        group_id = group_path[depth]
        for shape in shapes:
            if shape.shape_id != group_id or not isinstance(shape, GroupShape):
                continue
            found = find_in_groups(shape.shapes, depth + 1)
            if found is not None:
                return found
        return None

    found = find_in_groups(slide.shapes, 0)
    if found is not None:
        return found

    # Some commercial templates reuse group ids. If the recorded path is stale,
    # a unique slide-wide shape id is still a reliable address.
    matches = []

    def collect(shapes):
        for shape in shapes:
            if shape.shape_id == shape_id:
                matches.append(shape)
            if isinstance(shape, GroupShape):
                collect(shape.shapes)

    collect(slide.shapes)
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise ValueError(f"形状 {shape_id} 在组合路径中有多个候选")
    raise ValueError(f"找不到形状 {shape_id}（组合路径 {list(group_path)}）")


def restore_agenda_badges(slide, layout) -> None:
    """Restore agenda item numbers independently from the output slide ordinal."""
    if layout.layout_type != "agenda":
        return
    for slot in layout.slots:
        if (
            slot.slot_role in {"badge_or_index", "page_number"}
            and re.fullmatch(r"\d{1,2}", slot.sample_text)
        ):
            shape = find_shape_by_path(slide, slot.group_path, slot.shape_id)
            if shape.text != slot.sample_text:
                replace_text(shape.text_frame, [slot.sample_text])


def _rgb(value: str | None) -> RGBColor | None:
    if not value:
        return None
    cleaned = value.strip().lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", cleaned):
        return None
    return RGBColor.from_string(cleaned.upper())


def sync_navigation(slide, layout, page, profile, navigation_labels: Sequence[str]) -> None:
    """Write current section labels and move the single navigation highlight."""
    nav_slots = [slot for slot in layout.slots if slot.role == "navigation_item"]
    if not nav_slots:
        return
    defaults = [item.label for item in profile.navigation.items]
    labels = list(navigation_labels)
    if not labels:
        labels = defaults
    by_index = {slot.navigation_index: slot for slot in nav_slots if slot.navigation_index is not None}
    for nav_index, slot in by_index.items():
        if nav_index >= len(labels):
            continue
        shape = find_shape_by_path(slide, slot.group_path, slot.shape_id)
        if shape.has_text_frame:
            replace_text(shape.text_frame, [labels[nav_index]])

    active_index = min(page.section_idx, max(0, len(profile.navigation.items) - 1))
    active_item = (
        profile.navigation.items[active_index]
        if profile.navigation.items and active_index < len(profile.navigation.items)
        else None
    )
    if active_item is None or active_item.highlight_bounds_emu is None:
        return

    candidate = None
    for item in profile.navigation.items:
        if item.highlight_shape_id is None:
            continue
        try:
            candidate = find_shape_by_path(slide, item.highlight_group_path, item.highlight_shape_id)
            break
        except ValueError:
            continue
    left, top, width, height = active_item.highlight_bounds_emu
    if candidate is None:
        candidate = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Emu(left),
            Emu(top),
            Emu(width),
            Emu(height),
        )
        candidate.name = "Navigation highlight"
        sp_tree = slide.shapes._spTree
        element = candidate._element
        sp_tree.remove(element)
        sp_tree.insert(2, element)
    else:
        candidate.left = Emu(left)
        candidate.top = Emu(top)
        candidate.width = Emu(width)
        candidate.height = Emu(height)
    fill_rgb = _rgb(active_item.highlight_fill_rgb) or _rgb(
        next((item.highlight_fill_rgb for item in profile.navigation.items if item.highlight_fill_rgb), None)
    )
    if fill_rgb is not None:
        candidate.fill.solid()
        candidate.fill.fore_color.rgb = fill_rgb
        candidate.line.fill.background()


def sync_page_number(slide, page_number: int) -> None:
    for shape, _, _ in walk_slide_shapes(slide.shapes):
        is_number = (
            shape.is_placeholder
            and shape.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER
        ) or bool(re.search(r"page[ _-]?number|页码", shape.name, re.I))
        if is_number and shape.has_text_frame:
            replace_text(shape.text_frame, [str(page_number)])


def write_speaker_notes(slide, text: str) -> None:
    if text.strip():
        slide.notes_slide.notes_text_frame.text = text.strip()


def _write_paragraph(paragraph, text: str) -> None:
    runs = paragraph.r_lst
    if not runs:
        run = paragraph.add_r()
        default = paragraph.pPr.defRPr if paragraph.pPr is not None else None
        if default is None:
            default = paragraph.endParaRPr
        if default is not None:
            properties = deepcopy(default)
            properties.tag = qn("a:rPr")
            run.insert(0, properties)
        runs = [run]
    runs[0].text = text
    for run in runs[1:]:
        run.text = ""
    for element in list(paragraph):
        if element.tag in (qn("a:br"), qn("a:fld")):
            paragraph.remove(element)


def replace_text(text_frame, paragraphs: Sequence[str]) -> None:
    """Edit run text while retaining paragraph and character formatting."""
    texts = list(paragraphs) or [""]
    text_body = text_frame._txBody
    original = text_body.p_lst
    if not original:
        original = [text_body.add_p()]
    for _ in range(len(original), len(texts)):
        text_body.append(deepcopy(original[-1]))
    current = text_body.p_lst
    for paragraph in current[len(texts):]:
        text_body.remove(paragraph)
    for paragraph, text in zip(current, texts):
        _write_paragraph(paragraph, text)


def _picture_data(image_path: Path, cover_ratio: float | None) -> tuple[BytesIO, tuple[int, int]]:
    original = BytesIO(image_path.read_bytes())
    with Image.open(original) as image:
        if (
            cover_ratio is None
            and image.format in {"BMP", "GIF", "JPEG", "PNG", "TIFF", "WMF"}
            and image.getexif().get(274, 1) == 1
        ):
            original.seek(0)
            return original, image.size
        normalized = ImageOps.exif_transpose(image)
        mode = "RGBA" if "A" in normalized.getbands() or "transparency" in normalized.info else "RGB"
        normalized = normalized.convert(mode)
        if cover_ratio is not None:
            width, height = normalized.size
            bounds = (
                max(1, min(width, round(height * cover_ratio))),
                max(1, min(height, round(width / cover_ratio))),
            )
            normalized = ImageOps.fit(normalized, bounds, Image.Resampling.LANCZOS)
        converted = BytesIO()
        normalized.save(converted, format="PNG")
        converted.seek(0)
        return converted, normalized.size


def _discard_shape(shape) -> None:
    """Remove sample content while preserving references from timing and connectors."""
    root = shape.part._element
    shape_id = str(shape.shape_id)
    linked = any(
        node.get("spid") == shape_id
        or (node.tag in (qn("a:stCxn"), qn("a:endCxn")) and node.get("id") == shape_id)
        for node in root.iter()
    )
    if linked:
        shape._element._nvXxPr.cNvPr.set("hidden", "1")
        return
    source = shape._element
    old_ids = {value for _, _, value in _relationship_attributes(source)}
    source.getparent().remove(source)
    _drop_unused_relations(shape.part, old_ids)


def _drop_unused_relations(part, candidates: set[str]) -> None:
    if candidates:
        remaining = {value for _, _, value in _relationship_attributes(part._element)}
        for old_id in candidates - remaining:
            if old_id in part.rels:
                part.drop_rel(old_id)


def replace_picture(shape, image_path: Path, fit_mode: FitMode = "contain") -> None:
    """Replace the picture in the same parent and z-order."""
    left, top, width, height = shape.left, shape.top, shape.width, shape.height
    if not width or not height:
        raise ValueError(f"图片槽位 {shape.shape_id} 的框宽或框高无效")
    if fit_mode not in ("contain", "cover"):
        raise ValueError(f"无效的图片适配模式 {fit_mode}")

    cover_ratio = width / height if fit_mode == "cover" else None
    stream, (pixels_w, pixels_h) = _picture_data(Path(image_path), cover_ratio)
    picture_part, r_id = shape.part.get_or_add_image_part(stream)
    if fit_mode == "contain":
        scale = min(width / pixels_w, height / pixels_h)
        new_width, new_height = max(1, round(pixels_w * scale)), max(1, round(pixels_h * scale))
        left += (width - new_width) // 2
        top += (height - new_height) // 2
    else:
        new_width, new_height = width, height

    replacement = CT_Picture.new_pic(
        shape.shape_id, "Picture", picture_part.desc, r_id, left, top, new_width, new_height,
    )
    if fit_mode == "cover":
        replacement.crop_to_fit((pixels_w, pixels_h), (width, height))
    source = shape._element
    replacement_nv = replacement.nvPicPr.cNvPr
    original_nv = source._nvXxPr.cNvPr
    replacement_nv.attrib.update(original_nv.attrib)
    replacement_nv.set("descr", picture_part.desc)
    for child in original_nv:
        replacement_nv.append(deepcopy(child))

    replacement.rot = shape.rotation
    if source.xfrm is not None:
        xfrm = replacement.get_or_add_xfrm()
        for flag in ("flipH", "flipV"):
            if flag in source.xfrm.attrib:
                xfrm.set(flag, source.xfrm.get(flag))
    if isinstance(source, CT_Picture):
        if fit_mode == "cover":
            for tag in ("a:prstGeom", "a:custGeom"):
                geometry = source.spPr.find(qn(tag))
                if geometry is not None:
                    replacement.spPr.replace(replacement.spPr.prstGeom, deepcopy(geometry))
                    break
        for tag in ("a:ln", "a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d"):
            prop = source.spPr.find(qn(tag))
            if prop is not None:
                replacement.spPr.append(deepcopy(prop))
        placeholder = source.ph
        if placeholder is not None:
            replacement.nvPicPr.nvPr.append(deepcopy(placeholder))
    elif source.ph is not None:
        replacement.nvPicPr.nvPr.append(deepcopy(source.ph))

    old_ids = {value for _, _, value in _relationship_attributes(source)}
    source.getparent().replace(source, replacement)
    _drop_unused_relations(shape.part, old_ids)


def fill_table(
    table,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    *,
    compact_groups: bool = False,
    accent_hex: str | None = None,
    light_hex: str | None = None,
    dark_hex: str | None = None,
) -> None:
    """Mutate native cells and copy the final styled row when growth is required."""
    display_rows = []
    previous_label = ""
    for row in rows:
        label = row[0] if row else ""
        repeated_multiline_label = compact_groups and label == previous_label and "\n" in label
        display_rows.append(["", *row[1:]] if repeated_multiline_label else row)
        previous_label = label
    data = [headers, *display_rows] if headers else display_rows
    original_count = len(table.rows)
    if len(data) > original_count:
        row_template = table._tbl.tr_lst[-1]
        for _ in range(original_count, len(data)):
            row = deepcopy(row_template)
            for cell in row.tc_lst:
                cell.attrib.pop("rowSpan", None)
                cell.attrib.pop("vMerge", None)
            table._tbl.append(row)
        table.notify_height_changed()
    elif 0 < len(data) < original_count and not any(cell.is_merge_origin for cell in table.iter_cells()):
        for row in list(table._tbl.tr_lst)[len(data):]:
            table._tbl.remove(row)
        table.notify_height_changed()

    for row_index, row in enumerate(table.rows):
        values = data[row_index] if row_index < len(data) else ()
        value_iter = iter(values)
        for cell in row.cells:
            value = "" if cell.is_spanned else next(value_iter, "")
            replace_text(cell.text_frame, [value])
            is_header = bool(headers) and row_index == 0
            if is_header and _rgb(accent_hex):
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(accent_hex)
            elif row_index % 2 == 0 and _rgb(light_hex):
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(light_hex)
            text_color = RGBColor(255, 255, 255) if is_header else _rgb(dark_hex)
            for paragraph in cell.text_frame.paragraphs:
                if re.fullmatch(r"[\s+\-−\d.,%‰/×xX()（）~～]+", paragraph.text):
                    paragraph.alignment = PP_ALIGN.RIGHT
                elif is_header:
                    paragraph.alignment = PP_ALIGN.LEFT
                for run in paragraph.runs:
                    if text_color is not None:
                        run.font.color.rgb = text_color
                    if is_header:
                        run.font.bold = True


def _fit_table_to_slide(shape, slide_height: int) -> None:
    """Reduce native-table typography only when its estimated render exceeds the safe body area."""
    table = shape.table
    if not len(table.rows):
        return
    target_height = max(int(shape.height or 0), len(table.rows) * Pt(16))
    row_height = max(Pt(14), target_height // len(table.rows))
    for row in table.rows:
        row.height = row_height
    max_bottom = int(slide_height * 0.92)
    bounds = (shape.left, shape.top, shape.width, target_height)
    rendered = estimate_table_rendered_bounds(shape, bounds)
    if rendered[1] + rendered[3] <= max_bottom:
        return
    for header_pt, body_pt in ((11.0, 10.0), (10.5, 9.5), (10.0, 9.0), (9.0, 8.0)):
        for row_index, row in enumerate(table.rows):
            for cell in row.cells:
                cell.margin_top = cell.margin_bottom = Pt(2)
                cell.text_frame.word_wrap = True
                for paragraph in cell.text_frame.paragraphs:
                    paragraph.line_spacing = 1.0
                    for run in paragraph.runs:
                        run.font.size = Pt(header_pt if row_index == 0 else body_pt)
        rendered = estimate_table_rendered_bounds(shape, bounds)
        if rendered[1] + rendered[3] <= max_bottom:
            return


def _default_size(text_body, level: int) -> int | None:
    styles = text_body.find(qn("a:lstStyle"))
    return _style_size(styles, level)


def _style_size(styles, level: int) -> int | None:
    if styles is None:
        return None
    for selector in (f"a:lvl{level + 1}pPr", "a:defPPr"):
        properties = styles.find(f"{qn(selector)}/{qn('a:defRPr')}")
        if properties is not None and properties.get("sz"):
            return int(properties.get("sz"))
    return None


def _paragraph_size(paragraph) -> int | None:
    properties = paragraph.pPr.defRPr if paragraph.pPr is not None else None
    if properties is not None and properties.get("sz"):
        return int(properties.get("sz"))
    return None


def _inherited_size(shape, slide, paragraph, level: int) -> int:
    size = _paragraph_size(paragraph) or _default_size(shape.text_frame._txBody, level)
    if size:
        return size
    if shape.is_placeholder:
        placeholder = shape._base_placeholder
        while placeholder is not None:
            if placeholder.has_text_frame:
                text_body = placeholder.text_frame._txBody
                size = _default_size(text_body, level)
                if not size and text_body.p_lst:
                    size = _paragraph_size(text_body.p_lst[min(level, len(text_body.p_lst) - 1)])
                if size:
                    return size
            placeholder = getattr(placeholder, "_base_placeholder", None)
    style_name = "otherStyle"
    if shape.is_placeholder:
        title_types = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE)
        style_name = "titleStyle" if shape.placeholder_format.type in title_types else "bodyStyle"
    styles = slide.slide_layout.slide_master._element.find(f"{qn('p:txStyles')}/{qn('p:' + style_name)}")
    defaults = slide.part.package.presentation_part._element.find(qn("p:defaultTextStyle"))
    return _style_size(styles, level) or _style_size(defaults, level) or 1800


def _reduce_font(shape, slide, points: float) -> None:
    for paragraph in shape.text_frame._txBody.p_lst:
        level = paragraph.pPr.lvl if paragraph.pPr is not None else 0
        for run in paragraph.r_lst:
            size = run.rPr.get("sz") if run.rPr is not None else None
            original = int(size) if size else _inherited_size(shape, slide, paragraph, level)
            if original > 1000:
                run.get_or_add_rPr().set("sz", str(max(1000, original - round(points * 100))))


def _retarget_slide_links(prs, first_clone_by_part, original_parts) -> None:
    # Shared slide layouts and masters can carry native slide jumps too.
    for part in list(prs.part.package.iter_parts()):
        if part is prs.part or part in original_parts:
            continue
        links = [
            (r_id, relationship.target_part)
            for r_id, relationship in part.rels.items()
            if relationship.reltype == RT.SLIDE
            and not relationship.is_external
            and relationship.target_part in original_parts
        ]
        if not links:
            continue
        xml = getattr(part, "_element", None)
        is_blob_xml = xml is None and part.content_type.endswith(("+xml", "/xml"))
        if is_blob_xml:
            xml = parse_xml(part.blob)
        for r_id, target in links:
            part.rels.pop(r_id)
            replacement = first_clone_by_part.get(target)
            new_id = part.relate_to(replacement.part, RT.SLIDE) if replacement is not None else None
            if xml is None or new_id == r_id:
                continue
            for node, attribute, value in list(_relationship_attributes(xml)):
                if value != r_id:
                    continue
                if new_id is not None:
                    node.set(attribute, new_id)
                elif node.tag in (qn("a:hlinkClick"), qn("a:hlinkHover")):
                    node.getparent().remove(node)
                else:
                    del node.attrib[attribute]
        if is_blob_xml:
            part.blob = serialize_part_xml(xml)


def _refresh_custom_shows(prs, original_by_id, id_by_part, first_clone_by_part) -> None:
    show_list = prs._element.find(qn("p:custShowLst"))
    if show_list is None:
        return
    removed = set()
    for show in show_list.findall(qn("p:custShow")):
        members = show.find(qn("p:sldLst"))
        if members is None:
            continue
        for item in members.findall(qn("p:sld")):
            original = original_by_id.get(item.get(qn("r:id")))
            if original is None:
                continue
            new_slide = first_clone_by_part.get(original)
            if new_slide is None:
                members.remove(item)
            else:
                item.set(qn("r:id"), id_by_part[new_slide.part])
        if not members.findall(qn("p:sld")):
            removed.add(show.get("id"))
            show_list.remove(show)
    if not show_list.findall(qn("p:custShow")):
        prs._element.remove(show_list)

    if removed:
        for relationship in prs.part.rels.values():
            if relationship.reltype == RT.PRES_PROPS and not relationship.is_external:
                props = relationship.target_part
                xml = parse_xml(props.blob)
                selection = xml.find(f"{qn('p:showPr')}/{qn('p:custShow')}")
                if selection is not None and selection.get("id") in removed:
                    selection.getparent().replace(selection, OxmlElement("p:sldAll"))
                    props.blob = serialize_part_xml(xml)


def _remove_template_slides(prs, originals, original_ids, clones, first_clone_by_part) -> None:
    slide_list = prs.slides._sldIdLst
    original_by_id = {element.rId: slide.part for element, slide in zip(original_ids, originals)}
    id_by_part = {slide.part: element.rId for slide, element in zip(clones, list(slide_list)[len(originals):])}
    # Keep custom shows usable and discard section memberships tied to the old order.
    _refresh_custom_shows(prs, original_by_id, id_by_part, first_clone_by_part)
    for sections in list(prs._element.iter(_P14_NS + "sectionLst")):
        ext = sections.getparent()
        ext.remove(sections)
        if len(ext) == 0 and ext.tag == qn("p:ext"):
            ext.getparent().remove(ext)
    for element in original_ids:
        r_id = element.rId
        slide_list.remove(element)
        prs.part.drop_rel(r_id)


def build_pptx(
    template_path: Path,
    schema: TemplateSchema,
    bundle: SourceBundle,
    plan: SlidePlan,
    output_path: Path,
    *,
    font_reductions: dict[tuple[int, str], float] | None = None,
    removed_images: set[tuple[int, str]] | None = None,
) -> Path:
    """Write the slide plan atomically using the template as the working package."""
    prs = Presentation(template_path)
    originals = list(prs.slides)
    original_ids = list(prs.slides._sldIdLst)
    schema_slides = {slide.template_slide_index: slide for slide in schema.slides if slide.usable}
    images = {asset.image_id: asset for asset in bundle.images}
    clones = []
    first_clone_by_part = {}

    for page in plan.slides:
        index = page.template_slide_index
        if index not in schema_slides or index >= len(originals):
            raise ValueError(f"第 {page.page_number} 页引用了不可用的模板页 {index}")
        source = originals[index]
        slide = clone_slide(prs, source)
        clones.append(slide)
        first_clone_by_part.setdefault(source.part, slide)
        slots = {slot.slot_id: slot for slot in schema_slides[index].slots}
        diagram_spec = page.diagram_spec if page.visual_route == "editable_diagram" else None
        svg_content = page.svg_content if page.visual_route == "editable_diagram" else None
        has_diagram = diagram_spec is not None or bool(svg_content)
        diagram_slot = None
        if has_diagram:
            diagram_slot = max(
                (
                    slot for slot in slots.values()
                    if slot.slot_type == "image" and slot.bounds_emu
                ),
                key=lambda slot: slot.bounds_emu[2] * slot.bounds_emu[3],
                default=None,
            )
        diagram_bounds = None
        if has_diagram:
            if diagram_slot is not None:
                diagram_bounds = diagram_slot.bounds_emu
                target = find_shape_by_path(
                    slide,
                    diagram_slot.group_path,
                    diagram_slot.shape_id,
                )
                _discard_shape(target)
            else:
                title_bottoms = [
                    slot.bounds_emu[1] + slot.bounds_emu[3]
                    for slot in slots.values()
                    if slot.bounds_emu
                    and (slot.role == "slide_title" or slot.slot_role == "title")
                ]
                left = int(prs.slide_width * 0.08)
                top = max(
                    int(prs.slide_height * 0.20),
                    (max(title_bottoms) if title_bottoms else 0) + int(prs.slide_height * 0.04),
                )
                bottom = int(prs.slide_height * 0.92)
                diagram_bounds = (
                    left,
                    top,
                    int(prs.slide_width * 0.84),
                    max(1, bottom - top),
                )
        protected_addresses = {
            (slot.shape_id, tuple(slot.group_path))
            for slot in slots.values()
        }
        unknown = page.slot_fills.keys() - slots.keys()
        if unknown:
            raise ValueError(f"第 {page.page_number} 页含未知槽位 {', '.join(sorted(unknown))}")
        for item in schema_slides[index].strip_shapes:
            if (item.shape_id, tuple(item.group_path)) in protected_addresses:
                continue
            _discard_shape(find_shape_by_path(slide, item.group_path, item.shape_id))
        for item in schema_slides[index].omitted_samples:
            if (item.shape_id, tuple(item.group_path)) in protected_addresses:
                continue
            _discard_shape(find_shape_by_path(slide, item.group_path, item.shape_id))
        for slot_id, slot in slots.items():
            if diagram_slot is not None and slot_id == diagram_slot.slot_id:
                continue
            if not slot.writable:
                continue
            fill = page.slot_fills.get(slot_id)
            if fill is not None and fill.type != slot.slot_type:
                raise ValueError(f"槽位 {slot_id} 的内容类型不匹配")
            if slot.role == "navigation_item" and fill is None:
                continue
            shape = find_shape_by_path(slide, slot.group_path, slot.shape_id)
            if slot.slot_type == "text":
                replace_text(shape.text_frame, fill.paragraphs if isinstance(fill, TextFill) else [])
                points = (font_reductions or {}).get((page.page_number, slot_id), 0)
                points += page.font_reductions.get(slot_id, 0)
                if points > 0:
                    _reduce_font(shape, slide, points)
            elif slot.slot_type == "table":
                if isinstance(fill, TableFill) and any(cell.strip() for row in [fill.headers, *fill.rows] for cell in row):
                    fill_table(
                        shape.table,
                        fill.headers,
                        fill.rows,
                        compact_groups=bool(schema.layout_revision),
                        accent_hex=schema.theme_colors.get("accent1"),
                        light_hex=schema.theme_colors.get("lt2"),
                        dark_hex=schema.theme_colors.get("dk1"),
                    )
                    _fit_table_to_slide(shape, prs.slide_height)
                elif schema.layout_revision:
                    _discard_shape(shape)
                else:
                    fill_table(shape.table, [], [])
            elif (page.page_number, slot_id) in (removed_images or set()):
                _discard_shape(shape)
            elif isinstance(fill, ImageFill):
                if fill.image_id not in images:
                    raise ValueError(f"槽位 {slot_id} 引用了未知图片 {fill.image_id}")
                replace_picture(shape, Path(images[fill.image_id].local_path), fill.fit_mode)
            elif schema.layout_revision:
                _discard_shape(shape)
        if has_diagram and diagram_bounds is not None:
            for shape, _, _ in list(walk_slide_shapes(slide.shapes)):
                if shape.has_chart or shape.has_table:
                    _discard_shape(shape)
            palette = [
                color for name, color in schema.theme_colors.items()
                if name in {"accent1", "accent2", "accent3", "dk2", "lt2"}
            ]
            if diagram_spec is not None:
                compile_diagram(slide, diagram_spec, diagram_bounds, palette)
            elif svg_content:
                try:
                    count = inject_svg_into_slide_slot(
                        slide,
                        svg_content,
                        *diagram_bounds,
                        theme_palette=schema.theme_colors,
                    )
                    if count < 1:
                        raise SVGInjectionError("SVG 没有生成可编辑图形")
                except SVGInjectionError as exc:
                    raise ValueError(
                        f"第 {page.page_number} 页 SVG 图示转换失败：{exc}"
                    ) from exc
        for icon in page.icon_placements:
            inject_icon_into_slide(
                slide,
                icon.query_or_id,
                icon.left_in,
                icon.top_in,
                icon.size_in,
                icon.color_hex,
            )
        sync_navigation(
            slide,
            schema_slides[index],
            page,
            schema,
            plan.navigation_labels,
        )
        sync_page_number(slide, page.page_number)
        restore_agenda_badges(slide, schema_slides[index])
        if plan.enable_speaker_notes:
            write_speaker_notes(slide, page.speaker_notes)

    _retarget_slide_links(prs, first_clone_by_part, {slide.part for slide in originals})
    _remove_template_slides(prs, originals, original_ids, clones, first_clone_by_part)

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=output.parent, suffix=".pptx", delete=False) as temporary:
        temp_path = Path(temporary.name)
    try:
        prs.save(temp_path)
        temp_path.replace(output)
    finally:
        temp_path.unlink(missing_ok=True)
    return output
