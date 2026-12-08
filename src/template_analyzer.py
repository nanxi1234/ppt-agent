"""Extract reversible slot identifiers and optional vision semantics from templates."""

import json
import logging
import math
import re
from collections import Counter
from collections.abc import Callable
from hashlib import file_digest, sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.shapes.picture import Picture
from pptx.util import Emu, Pt
from pydantic import ValidationError

from .llm_client import ModelClient, ModelError
from .models import (
    ShapeAddress,
    TemplateCleaningSummary,
    TemplateHealthReport,
    TemplateNavigation,
    TemplateNavigationItem,
    TemplatePair,
    TemplateSchema,
    TemplateSlideSchema,
    TemplateSlot,
)
from .pptx_geometry import walk_slide_shapes
from .prompts.template_tagging import TEMPLATE_TAGGING_PROMPT
from .rendering import RenderUnavailable, render_slides

LOG = logging.getLogger(__name__)
_TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}
_FIXED_TYPES = {
    PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.HEADER, PP_PLACEHOLDER.FOOTER,
}
_FIXED_NAME = re.compile(
    r"\b(?:logo|footer|header|page[ _-]?number|watermark|copyright|crest|emblem|icon)\b"
    r"|商标|页脚|页眉|页码|水印|版权|校徽|徽标|图标",
    re.I,
)
_FOOTNOTE_ROLES = {"citation", "glossary"}
_REFERENCE = re.compile(
    r"\b(?:doi\s*[:：]?\s*10\.\d{4,9}/|pmid\s*[:：]?\s*\d{6,9}\b|(?:dx\.)?doi\.org/10\.\d{4,9}/)"
    r"|\bet\s+al\b[^;；\n]{0,100}\b(?:19|20)\d{2}\b"
    r"|\b(?:19|20)\d{2}\s*[;,]\s*\d+(?:\s*\([^)]{1,12}\))?\s*:\s*[a-z]?\d+",
    re.I,
)
_ABBREVIATION_DEFINITION = re.compile(
    r"(?:^|[;；\n])\s*(?:abbreviations?\s*[:：]|缩略语\s*[:：])?\s*"
    r"([A-Za-z][A-Za-z\dβγΔ/-]{1,19})\s*(?:[,，:：=]|\s[-–—]\s)\s*"
    r"([^;；\n]{2,180})",
    re.I,
)
_COPYRIGHT = re.compile(r"^(?:©|copyright\b|版权所有)", re.I)
_DATA_NOTE = re.compile(r"^(?:数据(?:以|按)|data (?:are )?(?:presented|shown|reported)\b).*(?:[nN]\s*[=(（]|[%％])", re.I | re.S)
_AXIS_TICK = re.compile(r"[+−-]?\d+(?:\.\d+)?[%％]?")
_LAYOUT_REVISION = 14
_AGENDA_NUMBER = re.compile(r"0?([1-9]\d?)")
_CLOSING_TEXT = re.compile(r"感谢|谢谢(?:聆听|观看)|thanks for (?:listening|watching)", re.I)
_REAL_CLOSING = re.compile(
    r"批评指正|感谢聆听|谢谢聆听|(?:^|\s)THANKS(?:\s|$)|Q\s*&\s*A",
    re.I,
)
_VENDOR_AD = re.compile(
    r"使用说明|视频教程|扫码观看|微信视频号|HasonPPT|关注我的|校徽批量替换|"
    r"幻灯片母版|删除原有校徽",
    re.I,
)
_GRADUATION_ACK = re.compile(
    r"研究生时光|衷心地感谢我的导师|(?:XXX|某某)教授",
    re.I,
)
_NAV_STEP_FRACTION = 0.025


def _footnote_role(text: str) -> str | None:
    acronyms = {
        key for key, meaning in _ABBREVIATION_DEFINITION.findall(text)
        if sum(character.isupper() for character in key) >= 2
        and any(character.isalpha() for character in meaning)
    }
    if len(acronyms) >= 2:
        return "glossary"
    if _REFERENCE.search(text):
        return "citation"
    return None


def _font_points(shape, role: str) -> float:
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.text.strip() and run.font.size is not None:
                return run.font.size.pt
        if paragraph.font.size is not None:
            return paragraph.font.size.pt
    if shape.is_placeholder:
        layout_shape = shape.part.slide.slide_layout.placeholders.get(idx=shape.placeholder_format.idx)
        if layout_shape is not None and layout_shape.has_text_frame:
            for paragraph in layout_shape.text_frame.paragraphs:
                if paragraph.font.size is not None:
                    return paragraph.font.size.pt
                for run in paragraph.runs:
                    if run.font.size is not None:
                        return run.font.size.pt
    return 32 if role == "slide_title" else 20


def _physical_text_role(shape, bounds, role: str, slide_width: int, slide_height: int) -> str:
    """Separate physical writing space from the model's semantic label."""
    left, top, width, height = bounds
    sample = shape.text_frame.text.strip()
    if role == "slide_title":
        return "title"
    if _AGENDA_NUMBER.fullmatch(sample):
        at_right_edge = left + width >= slide_width * 0.9
        at_bottom_edge = top + height >= slide_height * 0.9
        return "page_number" if at_bottom_edge and at_right_edge else "badge_or_index"
    if height >= Pt(60) and width >= Pt(160):
        return "body_slot"
    if height <= Pt(30):
        return "card_label"
    return "left_panel_title"


def _infer_adjacent_roles(slots: list[TemplateSlot]) -> list[TemplateSlot]:
    """Treat a 60 pt-or-taller text panel beside an illustration as body copy."""
    if not any(slot.slot_type == "image" for slot in slots):
        return slots
    result = []
    for slot in slots:
        if (
            slot.slot_type == "text"
            and slot.role != "slide_title"
            and slot.bounds_emu
            and slot.bounds_emu[3] >= Pt(60)
            and slot.bounds_emu[2] >= Pt(160)
        ):
            slot = slot.model_copy(update={"slot_role": "body_slot", "min_body_chars": 12})
        result.append(slot)
    return result


def _classify_agenda_badges(slots: list[TemplateSlot]) -> list[TemplateSlot]:
    """Mark a contiguous 01–NN list as agenda badges, never slide numbers."""
    candidates = []
    for slot in slots:
        if slot.slot_type != "text" or not slot.bounds_emu or slot.bounds_emu[3] > Pt(40):
            continue
        match = _AGENDA_NUMBER.fullmatch(slot.sample_text.strip())
        if match:
            candidates.append((int(match.group(1)), slot))
    values = {value for value, _ in candidates}
    if len(candidates) < 4 or values != set(range(1, len(candidates) + 1)):
        return slots
    badges = {slot.slot_id for _, slot in candidates}
    return [
        slot.model_copy(update={
            "role": "badge_or_index",
            "slot_role": "badge_or_index",
            "writable": False,
        }) if slot.slot_id in badges else slot
        for slot in slots
    ]


def _text_slot(shape, bounds, common: dict, role: str, slide_width: int, slide_height: int) -> TemplateSlot:
    frame = shape.text_frame
    paragraphs = [paragraph.text.strip() for paragraph in frame.paragraphs if paragraph.text.strip()]
    sample = "\n".join(paragraphs)
    length = sum(not character.isspace() for character in sample)
    if length >= 5:
        chars = max(1, round(length * 1.15))
        bullets = len(paragraphs)
    else:
        _, _, width, height = bounds
        rot = abs(float(getattr(shape, "rotation", 0.0) or 0.0)) % 180.0
        if 45.0 <= rot <= 135.0:
            width, height = height, width
        horizontal = max(1, width - frame.margin_left - frame.margin_right)
        vertical = max(1, height - frame.margin_top - frame.margin_bottom)
        points = _font_points(shape, role)
        chars_per_line = max(1, math.floor(Emu(horizontal).pt / points))
        lines = max(1, math.floor(Emu(vertical).pt / (points * 1.25)))
        bullets = 1 if role == "slide_title" else lines
        chars = chars_per_line * (1 if frame.word_wrap is False else lines)
    physical = _physical_text_role(shape, bounds, role, slide_width, slide_height)
    return TemplateSlot(
        **common, slot_type="text",
        role="badge_or_index" if physical == "badge_or_index" else role,
        writable=physical != "badge_or_index",
        sample_text=sample,
        max_chars=max(1, chars), max_bullets=max(1, bullets),
        slot_role=physical, title_font_pt=_font_points(shape, role),
        min_body_chars=12 if physical == "body_slot" else None,
    )


def _picture_key(shape):
    if isinstance(shape, Picture):
        try:
            return shape.image.sha1
        except (KeyError, ValueError, AttributeError):
            return None
    return None


def _picture_sha256(shape) -> str | None:
    if not isinstance(shape, Picture):
        return None
    try:
        return sha256(shape.image.blob).hexdigest()
    except (KeyError, ValueError, AttributeError):
        return None


def _normalized_label(text: str) -> str:
    return re.sub(r"\s+", " ", text.replace("\u00a0", " ")).strip()


def _slide_texts(tree) -> list[tuple[object, tuple[int, int, int, int], str]]:
    result = []
    for shape, _, bounds in tree:
        if not shape.has_text_frame:
            continue
        text = _normalized_label(shape.text_frame.text)
        if text:
            result.append((shape, bounds, text))
    return result


def _address_key(shape, path=()) -> tuple[int, tuple[int, ...]]:
    return int(shape.shape_id), tuple(int(value) for value in path)


def _cleanup_slide(
    index: int,
    tree,
    *,
    width: int,
    height: int,
    audience_scene: str,
) -> tuple[bool, bool, list[ShapeAddress]]:
    """Classify vendor/genre pages and return floating annotation shapes to strip."""
    texts = _slide_texts(tree)
    vendor_matches = [(shape, bounds, text) for shape, bounds, text in texts if _VENDOR_AD.search(text)]
    vendor_hits = sum(len(_VENDOR_AD.findall(text)) for _, _, text in vendor_matches)
    ad_navigation_terms = any(re.search(r"使用说明|视频教程|扫码观看|幻灯片母版", text, re.I)
                              for _, _, text in vendor_matches)
    is_ad = bool(vendor_matches) and (
        (vendor_hits >= 2 and len(texts) <= 4)
        or (ad_navigation_terms and len(texts) <= 5)
        or (len(vendor_matches) >= 2 and len(texts) <= 8)
    )
    genre_skipped = audience_scene == "paper_group_meeting" and any(
        _GRADUATION_ACK.search(text) for _, _, text in texts
    )
    if is_ad or genre_skipped or not vendor_matches:
        return is_ad, genre_skipped, []

    strip: dict[tuple[int, tuple[int, ...]], ShapeAddress] = {}
    matched_regions = []
    for shape, path, bounds in tree:
        if shape.has_text_frame and _VENDOR_AD.search(shape.text_frame.text):
            address = ShapeAddress(shape_id=shape.shape_id, group_path=list(path))
            strip[_address_key(shape, path)] = address
            matched_regions.append(bounds)

    slide_area = max(1, width * height)
    for shape, path, bounds in tree:
        left, top, shape_w, shape_h = bounds
        area = max(0, shape_w) * max(0, shape_h)
        if area <= 0 or area > slide_area * 0.38:
            continue
        if shape.has_text_frame and shape.text_frame.text.strip():
            continue
        center_x, center_y = left + shape_w / 2, top + shape_h / 2
        for match_left, match_top, match_w, match_h in matched_regions:
            if (
                match_left - width * 0.01 <= center_x <= match_left + match_w + width * 0.01
                and match_top - height * 0.01 <= center_y <= match_top + match_h + height * 0.01
            ):
                address = ShapeAddress(shape_id=shape.shape_id, group_path=list(path))
                strip[_address_key(shape, path)] = address
                break
    return False, False, list(strip.values())


def _read_theme_colors(template_path: Path) -> dict[str, str]:
    namespace = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    try:
        with ZipFile(template_path) as archive:
            names = [name for name in archive.namelist() if name.startswith("ppt/theme/theme") and name.endswith(".xml")]
            if not names:
                return {}
            root = etree.fromstring(archive.read(sorted(names)[0]))
    except (OSError, KeyError, etree.XMLSyntaxError):
        return {}

    colors: dict[str, str] = {}
    for node in root.xpath(".//a:clrScheme/*", namespaces=namespace):
        name = etree.QName(node).localname
        value_node = node.find(".//a:srgbClr", namespaces=namespace)
        if value_node is not None and value_node.get("val"):
            colors[name] = f"#{value_node.get('val').upper()}"
            continue
        system_node = node.find(".//a:sysClr", namespaces=namespace)
        if system_node is not None and system_node.get("lastClr"):
            colors[name] = f"#{system_node.get('lastClr').upper()}"
    return colors


def _read_theme_fonts(template_path: Path) -> dict[str, str]:
    namespace = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    try:
        with ZipFile(template_path) as archive:
            names = [
                name for name in archive.namelist()
                if name.startswith("ppt/theme/theme") and name.endswith(".xml")
            ]
            if not names:
                return {}
            root = etree.fromstring(archive.read(sorted(names)[0]))
    except (OSError, KeyError, etree.XMLSyntaxError):
        return {}
    fonts: dict[str, str] = {}
    for role in ("major", "minor"):
        node = root.find(f".//a:fontScheme/a:{role}Font", namespaces=namespace)
        if node is None:
            continue
        for script, suffix in (("latin", "latin"), ("ea", "east_asian"), ("cs", "complex_script")):
            child = node.find(f"a:{script}", namespaces=namespace)
            if child is not None and child.get("typeface"):
                fonts[f"{role}_{suffix}"] = child.get("typeface")
    return fonts


def _health_report(
    slides: list[TemplateSlideSchema],
    navigation,
    cleaning: TemplateCleaningSummary,
    theme_fonts: dict[str, str],
) -> TemplateHealthReport:
    usable = [slide for slide in slides if slide.usable]
    layouts = sorted({slide.layout_type for slide in usable if slide.layout_type != "static"})
    warnings: list[str] = []
    score = 100
    if not navigation.items:
        warnings.append("未识别到可同步的章节导航")
        score -= 12
    if cleaning.closing_slide_index is None:
        warnings.append("未定位到真实致谢尾页")
        score -= 18
    if not any("table" in slide.supported_elements for slide in usable):
        warnings.append("模板缺少可编辑表格版式")
        score -= 8
    if not any("image" in slide.supported_elements for slide in usable):
        warnings.append("模板缺少可替换图片槽位")
        score -= 8
    if len(usable) < 3:
        warnings.append("可用内容版式少于 3 个")
        score -= 20
    if not theme_fonts:
        warnings.append("未解析到主题字体，跨端可能发生字宽漂移")
        score -= 7
    score = max(0, min(100, score))
    grade = "A" if score >= 85 else "B" if score >= 65 else "C"
    return TemplateHealthReport(
        grade=grade,
        score=score,
        slide_count=len(slides),
        usable_slide_count=len(usable),
        available_layouts=layouts,
        warnings=warnings,
    )


def _archetype_for_layout(layout: str, slots: list[TemplateSlot]) -> str:
    if layout == "agenda":
        return "toc"
    if layout == "cover":
        return "cover"
    if layout == "closing":
        return "closing"
    if layout == "table_page":
        return "native_table_plus_notes"
    if layout == "left_text_right_image":
        return "image_with_commentary"
    if layout == "image_page":
        return "image_page"
    if layout == "three_column_cards":
        return "three_visual_cards"
    if layout == "two_column":
        if any(slot.role == "citation" for slot in slots):
            return "references"
        return "two_column"
    if layout == "one_column":
        body = [slot for slot in slots if slot.slot_type == "text" and slot.role != "slide_title"]
        if len(body) >= 4:
            return "numbered_list_4"
    return "one_column"


def _paired_items(slots: list[TemplateSlot]) -> list[TemplatePair]:
    labels = [
        slot for slot in slots
        if slot.slot_type == "text" and slot.slot_role in {"card_label", "left_panel_title"}
    ]
    bodies = [slot for slot in slots if slot.slot_type == "text" and slot.slot_role == "body_slot"]
    images = [slot for slot in slots if slot.slot_type == "image"]
    count = max(len(labels), len(bodies), len(images))
    if count < 2 or (len(labels) < 2 and len(bodies) < 2):
        return []
    pairs = []
    for index in range(count):
        label = labels[index] if index < len(labels) else labels[-1] if labels else None
        body = bodies[index] if index < len(bodies) else None
        image = images[index] if index < len(images) else None
        if label is None:
            continue
        pairs.append(TemplatePair(
            label_slot_id=label.slot_id,
            body_slot_id=body.slot_id if body else None,
            image_slot_id=image.slot_id if image else None,
        ))
    return pairs


def _overlap_ratio(first, second) -> float:
    left = max(first[0], second[0])
    top = max(first[1], second[1])
    right = min(first[0] + first[2], second[0] + second[2])
    bottom = min(first[1] + first[3], second[1] + second[3])
    if right <= left or bottom <= top:
        return 0
    intersection = (right - left) * (bottom - top)
    return intersection / max(1, min(first[2] * first[3], second[2] * second[3]))


def _shape_fill_rgb(shape) -> str | None:
    try:
        rgb = shape.fill.fore_color.rgb
    except (AttributeError, TypeError, ValueError):
        return None
    return f"#{rgb}" if rgb is not None else None


def _find_navigation_groups(trees, width: int, height: int):
    observations: dict[tuple[str, int, str], list[dict]] = {}
    for slide_index, tree in enumerate(trees):
        seen: set[tuple[str, str]] = set()
        for shape, path, bounds in tree:
            if not shape.has_text_frame:
                continue
            label = _normalized_label(shape.text_frame.text)
            if not label or len(label) > 32 or "\n" in label or _VENDOR_AD.search(label):
                continue
            left, top, shape_w, shape_h = bounds
            center_x, center_y = left + shape_w / 2, top + shape_h / 2
            axis = None
            band = 0
            if left < width * 0.2 and shape_w < width * 0.2:
                axis = "left"
                band = round(left / max(1, width) / _NAV_STEP_FRACTION)
            elif top < height * 0.18 and shape_h < height * 0.08:
                axis = "top"
                band = round(top / max(1, height) / _NAV_STEP_FRACTION)
            if axis is None:
                continue
            duplicate_key = axis, label
            if duplicate_key in seen:
                continue
            seen.add(duplicate_key)
            observations.setdefault((axis, band, label), []).append({
                "slide_index": slide_index,
                "shape": shape,
                "path": tuple(path),
                "bounds": tuple(bounds),
                "center": (center_x, center_y),
            })

    groups: list[tuple[str, int, dict[str, list[dict]]]] = []
    candidates: dict[tuple[str, int], dict[str, list[dict]]] = {}
    for (axis, band, label), items in observations.items():
        if len({item["slide_index"] for item in items}) < 2:
            continue
        candidates.setdefault((axis, band), {})[label] = items
    for (axis, band), labels in candidates.items():
        if len(labels) < 3:
            continue
        common_pages = set.intersection(*(
            {item["slide_index"] for item in items}
            for items in labels.values()
        ))
        if len(common_pages) < 2:
            continue
        groups.append((axis, band, labels))
    groups.sort(key=lambda item: len(item[2]) * max(
        len(common_pages) for common_pages in [
            set.intersection(*({entry["slide_index"] for entry in items} for items in item[2].values()))
        ]
    ), reverse=True)
    return groups


def _detect_navigation(trees, schemas, width: int, height: int, entries_by_slide):
    groups = _find_navigation_groups(trees, width, height)
    if not groups:
        return TemplateNavigation(), schemas
    axis, _, labels = groups[0]
    ordered = sorted(
        labels.items(),
        key=lambda item: (
            sum(entry["bounds"][1] for entry in item[1]) / len(item[1])
            if axis == "left"
            else sum(entry["bounds"][0] for entry in item[1]) / len(item[1])
        ),
    )

    nav_items: list[TemplateNavigationItem] = []
    label_positions: dict[str, dict] = {}
    source_slides: set[int] = set()
    for nav_index, (label, entries) in enumerate(ordered):
        representative = entries[0]
        text_bounds = representative["bounds"]
        slide_index = representative["slide_index"]
        highlight_shape = None
        highlight_bounds = None
        for entry in entries:
            tree = trees[entry["slide_index"]]
            best_area = None
            for shape, path, bounds in tree:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    continue
                if _overlap_ratio(bounds, entry["bounds"]) < 0.45:
                    continue
                area = max(0, bounds[2]) * max(0, bounds[3])
                if area <= 0:
                    continue
                if best_area is None or area < best_area:
                    highlight_shape = (shape, path, bounds)
                    best_area = area
                    slide_index = entry["slide_index"]
                    text_bounds = entry["bounds"]
            if highlight_shape is not None:
                break
        if highlight_shape is not None:
            highlight_bounds = tuple(highlight_shape[2])
            highlight_shape_id = highlight_shape[0].shape_id
            highlight_path = list(highlight_shape[1])
            highlight_fill = _shape_fill_rgb(highlight_shape[0])
        else:
            padding_x = max(1, round(text_bounds[2] * 0.08))
            padding_y = max(1, round(text_bounds[3] * 0.2))
            highlight_bounds = (
                text_bounds[0] - padding_x,
                text_bounds[1] - padding_y,
                text_bounds[2] + 2 * padding_x,
                text_bounds[3] + 2 * padding_y,
            )
            highlight_shape_id = None
            highlight_path = []
            highlight_fill = None
        label_positions[label] = representative
        nav_items.append(TemplateNavigationItem(
            navigation_index=nav_index,
            label=label,
            text_bounds_emu=text_bounds,
            highlight_bounds_emu=highlight_bounds,
            highlight_shape_id=highlight_shape_id,
            highlight_group_path=highlight_path,
            highlight_fill_rgb=highlight_fill,
        ))

    representative_pages = {
        entry["slide_index"]
        for entries in labels.values()
        for entry in entries
    }
    for slide_index in representative_pages:
        page_entry_map = {
            (entry["shape_id"], tuple(entry["group_path"])): entry
            for entry in entries_by_slide[slide_index]
        }
        page_observations = {
            label: next((entry for entry in entries if entry["slide_index"] == slide_index), None)
            for label, entries in labels.items()
        }
        if sum(value is not None for value in page_observations.values()) < 3:
            continue
        schema = schemas[slide_index]
        slots = list(schema.slots)
        omitted = {(item.shape_id, tuple(item.group_path)) for item in schema.omitted_samples}
        for nav_index, (label, observation) in enumerate(ordered):
            if observation is None:
                current = page_observations.get(label)
                if current is None:
                    continue
                observation = current
            page_observation = page_observations.get(label)
            if page_observation is None:
                continue
            shape = page_observation["shape"]
            path = page_observation["path"]
            entry = page_entry_map.get(_address_key(shape, path))
            if entry is None:
                continue
            existing = next(
                (
                    slot for slot in slots
                    if (slot.shape_id, tuple(slot.group_path)) == _address_key(shape, path)
                ),
                None,
            )
            if existing is None:
                existing = TemplateSlot.model_validate({
                    key: value for key, value in entry.items()
                    if key in TemplateSlot.model_fields
                })
                slots.append(existing)
            updated = existing.model_copy(update={
                "role": "navigation_item",
                "slot_role": "card_label",
                "writable": True,
                "navigation_index": nav_index,
                "semantic_group": "navigation",
            })
            slots[slots.index(existing)] = updated
            omitted.discard((shape.shape_id, tuple(path)))
        schemas[slide_index] = schema.model_copy(update={
            "slots": slots,
            "omitted_samples": [
                item for item in schema.omitted_samples
                if (item.shape_id, tuple(item.group_path)) not in omitted
            ],
            "supported_elements": list(dict.fromkeys(
                [*schema.supported_elements, *[slot.slot_type for slot in slots]]
            )),
        })
        source_slides.add(slide_index)

    page_sets = [{entry["slide_index"] for entry in entries} for entries in labels.values()]
    common_pages = set.intersection(*page_sets)
    confidence = min(1.0, len(labels) / 5) * min(1.0, len(common_pages) / 4)
    return TemplateNavigation(
        axis=axis,
        items=nav_items,
        source_slide_indices=sorted(source_slides),
        confidence=round(confidence, 3),
    ), schemas


def _slide_schema(index, slots, readonly, width, height, names) -> TemplateSlideSchema:
    expanded_slots = []
    for slot in slots:
        bounds = slot.bounds_emu
        semantic_group = (
            "title" if slot.role == "slide_title"
            else "visual" if slot.slot_type in {"image", "table"}
            else "main_content"
        )
        expanded_slots.append(slot.model_copy(update={
            "xml_path": ".".join(str(value) for value in (*slot.group_path, slot.shape_id)),
            "width_in": round(bounds[2] / 914400, 3) if bounds else None,
            "height_in": round(bounds[3] / 914400, 3) if bounds else None,
            "max_zh_chars": slot.max_chars,
            "semantic_group": semantic_group,
        }))
    slots = expanded_slots
    agenda = bool(slots) and sum(slot.slot_role == "badge_or_index" for slot in slots) >= 4
    texts = [slot for slot in slots if slot.slot_type == "text" and slot.role not in _FOOTNOTE_ROLES]
    body = [slot for slot in texts if slot.role != "slide_title"]
    images = any(slot.slot_type == "image" for slot in slots)
    tables = any(slot.slot_type == "table" for slot in slots)
    if agenda:
        layout, meaning = "agenda", "目录、章节导航或连续的编号条目"
    elif index == 0 and texts and (names.get("title_layout") or not tables and len(texts) <= 2):
        layout, meaning = "cover", "封面或报告主题页"
    elif tables:
        layout, meaning = "table_page", "适合展示结构化指标或对比数据"
    elif images and texts:
        layout, meaning = "left_text_right_image", "适合图文并列讲解"
    elif images:
        layout, meaning = "image_page", "适合展示主要配图"
    else:
        centers = sorted(names["centers"][slot.slot_id] for slot in body)
        columns = sum(right - left > width * 0.13 for left, right in zip(centers, centers[1:])) + 1
        layouts = {2: ("two_column", "适合两个并列主题"), 3: ("three_column_cards", "适合三个并列要点")}
        layout, meaning = layouts.get(columns, ("one_column", "适合内容要点与说明"))
    usable = bool(texts or images or tables)
    if not usable:
        layout, meaning = "static", "无可替换槽位"
    archetype = _archetype_for_layout(layout, slots)
    return TemplateSlideSchema(
        template_slide_index=index, layout_type=layout, semantic_role=meaning, usable=usable,
        supported_elements=list(dict.fromkeys(slot.slot_type for slot in slots)),
        slots=slots, read_only_elements=readonly, visual_archetype=archetype,
        paired_items=_paired_items(slots),
    )


def _analyze_slide(slide, index, shapes, width, height, repeated, repeated_footers=None):
    slots = []
    entries = []
    readonly = []
    centers = {}
    omitted = []
    data_regions = [bounds for shape, _, bounds in shapes if shape.has_chart or shape.has_table or (
        isinstance(shape, Picture) and bounds[2] * bounds[3] >= width * height * 0.045
    )]
    for shape, path, bounds in shapes:
        address = ShapeAddress(shape_id=shape.shape_id, group_path=list(path))
        if shape.has_chart:
            readonly.append("chart")
            omitted.append(address)
            continue
        data = shape._element.xpath(".//a:graphicData")
        if any(node.get("uri", "").endswith("/diagram") for node in data):
            readonly.append("smartart")
            omitted.append(address)
            continue
        placeholder = shape.placeholder_format.type if shape.is_placeholder else None
        left, top, shape_w, shape_h = bounds
        if shape.shape_type == MSO_SHAPE_TYPE.LINE:
            x, y = left + shape_w / 2, top + shape_h / 2
            padding = height * 0.035
            if any(a - padding <= x <= a + w + padding and b - padding <= y <= b + h + padding
                   for a, b, w, h in data_regions):
                omitted.append(address)
            continue
        if shape_w <= 0 or shape_h <= 0 or placeholder in _FIXED_TYPES:
            continue
        key = f"s{index}_" + "_".join(str(value) for value in (*path, shape.shape_id))
        common = {"slot_id": key, **address.model_dump(), "bounds_emu": bounds}
        edge = top < height * 0.065 or top + shape_h > height * 0.92
        named_static = bool(_FIXED_NAME.search(shape.name))
        fixed = named_static
        footnote_role = None
        if isinstance(shape, Picture) or placeholder == PP_PLACEHOLDER.PICTURE:
            picture_key = _picture_key(shape)
            small = shape_w * shape_h < width * height * 0.045
            margin = left < width * 0.065 or left + shape_w > width * 0.95
            replaceable = (
                shape_w * shape_h > width * height * 0.12
                and not _FIXED_NAME.search(shape.name)
                and not placeholder in _FIXED_TYPES
            )
            named_static = fixed = fixed or (placeholder != PP_PLACEHOLDER.PICTURE and small and (
                edge or (margin and repeated[picture_key] > 1)
            ))
            if replaceable:
                named_static = fixed = False
            slot = TemplateSlot(
                **common,
                slot_type="image",
                role="replaceable_stock_photo" if replaceable else "visual_illustration",
                aspect_ratio=shape_w / shape_h,
                must_replace=replaceable,
                image_sha256=_picture_sha256(shape),
            )
        elif shape.has_table:
            slot = TemplateSlot(
                **common, slot_type="table", role="comparison_table", max_rows=len(shape.table.rows),
                max_cols=len(shape.table.columns),
            )
        elif shape.has_text_frame and (
            placeholder is not None or shape.text_frame.text.strip() or shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX
        ):
            title = placeholder in _TITLE_TYPES
            role = "slide_title" if title else "body"
            if not placeholder and not edge and top < height * 0.24 and _font_points(shape, role) >= 24:
                role = "slide_title"
            sample = shape.text_frame.text.strip()
            if shape_w < width * 0.12 and _AXIS_TICK.fullmatch(sample) and _font_points(shape, role) <= 14:
                x, y = left + shape_w / 2, top + shape_h / 2
                if any(a - width * 0.06 <= x <= a + w + width * 0.06 and b - height * 0.04 <= y <= b + h + height * 0.04
                       for a, b, w, h in data_regions):
                    omitted.append(address)
                    continue
            if edge and _COPYRIGHT.search(sample):
                named_static = fixed = True
            if not named_static:
                if _DATA_NOTE.search(sample):
                    footnote_role = "citation"
                elif edge and top >= height * 0.7:
                    footnote_role = _footnote_role(sample)
            if footnote_role is None:
                if top >= height * 0.96 and _font_points(shape, role) <= 11:
                    named_static = fixed = True
                if (
                    repeated_footers
                    and placeholder is None
                    and top >= height * 0.88
                    and sample
                    and repeated_footers[sample] > 1
                ):
                    named_static = fixed = True
                fixed = fixed or (placeholder is None and edge and (shape_h < height * 0.065 or _font_points(shape, role) <= 11))
                fixed = fixed or (placeholder is None and shape_h < height * 0.026)
                if not sample and placeholder is None and shape_w < width * 0.12:
                    fixed = True
            slot = _text_slot(shape, bounds, common, footnote_role or role, width, height)
        else:
            continue
        entries.append({
            **slot.model_dump(exclude_none=True), "shape_name": shape.name,
            "position_emu": bounds, "rule_suggests_static": fixed,
            "rule_is_fixed": named_static, "rule_footnote_role": footnote_role,
            "placeholder_type": placeholder.name if placeholder is not None else None,
        })
        if not fixed:
            slots.append(slot)
            centers[key] = left + shape_w / 2
        elif not named_static and slot.sample_text:
            omitted.append(address)
    slots = _classify_agenda_badges(_infer_adjacent_roles(slots))
    by_slot_id = {slot.slot_id: slot for slot in slots}
    for entry in entries:
        if (slot := by_slot_id.get(entry["slot_id"])) is not None:
            entry.update(slot.model_dump(exclude_none=True))
    names = {"title_layout": "title" in slide.slide_layout.name.lower(), "centers": centers}
    schema = _slide_schema(index, slots, list(dict.fromkeys(readonly)), width, height, names)
    return schema.model_copy(update={"omitted_samples": omitted}), entries


def _apply_tags(slide, entries, image, client):
    payload = {
        "template_slide_index": slide.template_slide_index,
        "read_only_elements": slide.read_only_elements,
        "candidate_slots": entries,
    }
    tags = client.complete(
        TEMPLATE_TAGGING_PROMPT + json.dumps(payload, ensure_ascii=False),
        TemplateSlideSchema, kind="vlm", image=image,
    )
    if tags.template_slide_index != slide.template_slide_index:
        raise ValueError("模型返回了错误的模板页号")
    candidates = {
        entry["slot_id"]: TemplateSlot.model_validate(
            {key: value for key, value in entry.items() if key in TemplateSlot.model_fields}
        )
        for entry in entries
    }
    grounded_geometry = {
        slot.slot_id: {
            "xml_path": slot.xml_path,
            "width_in": slot.width_in,
            "height_in": slot.height_in,
            "max_zh_chars": slot.max_zh_chars,
            "semantic_group": slot.semantic_group,
        }
        for slot in slide.slots
    }
    fixed_slots = {entry["slot_id"] for entry in entries if entry["rule_is_fixed"]}
    footnote_slots = {entry["slot_id"] for entry in entries if entry["rule_footnote_role"]}
    selected = {}
    for tagged in tags.slots:
        original = candidates.get(tagged.slot_id)
        if original is None or (tagged.shape_id, tagged.group_path, tagged.slot_type) != (
            original.shape_id, original.group_path, original.slot_type,
        ):
            raise ValueError(f"模型引用了未知的槽位 {tagged.slot_id}")
        if tagged.slot_id in footnote_slots:
            selected[tagged.slot_id] = original
        elif tagged.slot_id not in fixed_slots:
            selected[tagged.slot_id] = original.model_copy(update={
                "role": tagged.role,
                **grounded_geometry.get(tagged.slot_id, {}),
            })
    for entry in entries:
        slot_id = entry["slot_id"]
        if slot_id in footnote_slots:
            selected.setdefault(slot_id, candidates[slot_id])
    selected = {
        slot_id: slot.model_copy(update=grounded_geometry.get(slot_id, {}))
        for slot_id, slot in selected.items()
    }
    slots = _classify_agenda_badges(_infer_adjacent_roles(list(selected.values())))
    omitted = {(item.shape_id, tuple(item.group_path)): item for item in slide.omitted_samples}
    for key, candidate in candidates.items():
        address = candidate.shape_id, tuple(candidate.group_path)
        if key in selected:
            omitted.pop(address, None)
        elif key not in fixed_slots and (candidate.slot_type != "text" or candidate.sample_text):
            omitted[address] = ShapeAddress(shape_id=candidate.shape_id, group_path=candidate.group_path)
    return slide.model_copy(update={
        "layout_type": "agenda" if any(slot.slot_role == "badge_or_index" for slot in slots)
        else tags.layout_type,
        "semantic_role": tags.semantic_role,
        "slots": slots, "usable": tags.usable and any(slot.role not in _FOOTNOTE_ROLES for slot in slots),
        "supported_elements": list(dict.fromkeys(slot.slot_type for slot in slots)),
        "omitted_samples": list(omitted.values()),
    })


def _mark_closing_slide(slide: TemplateSlideSchema, *, force: bool = False) -> TemplateSlideSchema:
    """Keep the final acknowledgement page intact and reserve it for the deck end."""
    has_closing_text = any(
        slot.slot_type == "text" and _CLOSING_TEXT.search(slot.sample_text)
        for slot in slide.slots
    )
    if not has_closing_text and not force:
        return slide
    slots = [
        slot.model_copy(update={
            "writable": False,
            "slot_role": "closing_text" if slot.slot_type == "text" else slot.slot_role,
        })
        for slot in slide.slots
    ]
    return slide.model_copy(update={
        "layout_type": "closing",
        "visual_archetype": "closing",
        "semantic_role": "固定致谢页",
        "slots": slots,
        "usable": True,
    })


def analyze_template(
    template_path: Path,
    output_path: Path,
    *,
    force: bool = False,
    no_vlm: bool = False,
    audience_scene: str = "paper_group_meeting",
    client: ModelClient | None = None,
    progress: Callable[[str, int | None, int | None], None] | None = None,
) -> TemplateSchema:
    template_path, output_path = Path(template_path), Path(output_path)
    if template_path.resolve() == output_path.resolve():
        raise ValueError("模板与分析输出必须使用不同文件")
    with template_path.open("rb") as handle:
        digest = file_digest(handle, "sha256").hexdigest()
    if not force and output_path.is_file():
        try:
            cached = TemplateSchema.model_validate_json(output_path.read_bytes())
            if (
                cached.template_sha256 == digest
                and cached.layout_revision == _LAYOUT_REVISION
                and cached.audience_scene == audience_scene
            ):
                if progress:
                    progress("已读取模板索引", len(cached.slides), len(cached.slides))
                return cached
        except (OSError, ValidationError):
            LOG.warning("模板索引缓存不可读，将重新分析：%s", output_path)

    prs = Presentation(template_path)
    width, height = int(prs.slide_width), int(prs.slide_height)
    trees = [list(walk_slide_shapes(slide.shapes)) for slide in prs.slides]
    theme_colors = _read_theme_colors(template_path)
    theme_fonts = _read_theme_fonts(template_path)
    repeated: Counter[str] = Counter()
    repeated_footers: Counter[str] = Counter()
    for tree in trees:
        repeated.update({key for shape, _, _ in tree if (key := _picture_key(shape)) is not None})
        repeated_footers.update({
            shape.text_frame.text.strip()
            for shape, _, bounds in tree
            if shape.has_text_frame
            and not shape.is_placeholder
            and bounds[1] >= height * 0.88
            and shape.text_frame.text.strip()
        })

    screenshots = []
    if not no_vlm and trees:
        client = client if client is not None else ModelClient()
        if client.available("vlm"):
            try:
                if progress:
                    progress("渲染模板截图", None, None)
                screenshots = render_slides(template_path)
                if len(screenshots) != len(trees):
                    raise RenderUnavailable("模板截图页数与原文件不符")
            except RenderUnavailable as exc:
                screenshots = []
                LOG.warning("模板分析改用规则识别：%s", exc)
        else:
            LOG.warning("未配置视觉模型，模板分析使用规则识别")

    slides = []
    entries_by_slide = []
    vendor_ad_slides: list[int] = []
    genre_skipped_slides: list[int] = []
    strip_addresses: list[ShapeAddress] = []
    total = len(trees)
    if progress and total:
        progress("识别模板页的可编辑槽位", 0, total)
    for index, (slide, tree) in enumerate(zip(prs.slides, trees)):
        rule_schema, entries = _analyze_slide(slide, index, tree, width, height, repeated, repeated_footers)
        entries_by_slide.append(entries)
        is_vendor_ad, is_genre_skipped, strip = _cleanup_slide(
            index,
            tree,
            width=width,
            height=height,
            audience_scene=audience_scene,
        )
        if screenshots and entries:
            try:
                rule_schema = _apply_tags(rule_schema, entries, screenshots[index], client)
            except (ModelError, ValueError) as exc:
                LOG.warning("模板第 %d 页视觉打标失败，使用规则识别：%s", index + 1, exc)
        if is_vendor_ad or is_genre_skipped:
            rule_schema = rule_schema.model_copy(update={
                "usable": False,
                "is_vendor_ad_slide": is_vendor_ad,
                "is_genre_skipped": is_genre_skipped,
                "layout_type": "vendor_ad" if is_vendor_ad else "genre_skipped",
                "semantic_role": "商业模板说明或广告页" if is_vendor_ad else "与当前论文组会场景无关的致谢页",
            })
        if is_vendor_ad:
            vendor_ad_slides.append(index)
        if is_genre_skipped:
            genre_skipped_slides.append(index)
        if strip:
            strip_keys = {(item.shape_id, tuple(item.group_path)) for item in strip}
            retained_slots = [
                slot for slot in rule_schema.slots
                if (slot.shape_id, tuple(slot.group_path)) not in strip_keys
            ]
            rule_schema = rule_schema.model_copy(update={
                "strip_shapes": strip,
                "slots": retained_slots,
                "supported_elements": list(dict.fromkeys(slot.slot_type for slot in retained_slots)),
                "omitted_samples": [
                    item for item in rule_schema.omitted_samples
                    if (item.shape_id, tuple(item.group_path)) not in strip_keys
                ],
                "paired_items": _paired_items(retained_slots),
            })
            strip_addresses.extend(strip)
        slides.append(rule_schema)
        if progress:
            progress("识别模板页的可编辑槽位", index + 1, total)

    closing_slide_index = None
    for index in range(len(slides) - 1, -1, -1):
        if slides[index].is_vendor_ad_slide or slides[index].is_genre_skipped:
            continue
        if any(_REAL_CLOSING.search(text) for _, _, text in _slide_texts(trees[index])):
            slides[index] = _mark_closing_slide(slides[index], force=True)
            closing_slide_index = index
            break

    navigation, slides = _detect_navigation(
        trees,
        slides,
        width,
        height,
        entries_by_slide,
    )
    if navigation.items:
        navigation_items = []
        for item in navigation.items:
            text_slot_id = next(
                (
                    slot.slot_id
                    for slide in slides
                    if slide.template_slide_index in navigation.source_slide_indices
                    for slot in slide.slots
                    if slot.role == "navigation_item"
                    and slot.navigation_index == item.navigation_index
                ),
                None,
            )
            navigation_items.append(item.model_copy(update={"text_slot_id": text_slot_id}))
        navigation = navigation.model_copy(update={"items": navigation_items})

    replaceable_stock_photo_count = sum(
        slot.must_replace
        for slide in slides
        for slot in slide.slots
        if slot.slot_type == "image"
    )
    cleaning = TemplateCleaningSummary(
        vendor_ad_slides=vendor_ad_slides,
        genre_skipped_slides=genre_skipped_slides,
        strip_shape_count=len(strip_addresses),
        replaceable_stock_photo_count=replaceable_stock_photo_count,
        closing_slide_index=closing_slide_index,
    )
    health_report = _health_report(
        slides,
        navigation,
        cleaning,
        theme_fonts,
    )

    schema = TemplateSchema(
        template_name=template_path.name, template_sha256=digest,
        slide_width_emu=width, slide_height_emu=height, slides=slides,
        layout_revision=_LAYOUT_REVISION,
        audience_scene=audience_scene,
        theme_colors=theme_colors,
        theme_fonts=theme_fonts,
        navigation=navigation,
        cleaning=cleaning,
        health_report=health_report,
    )
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=output_path.parent, delete=False) as handle:
        staging = Path(handle.name)
        try:
            handle.write(schema.model_dump_json(indent=2, exclude_none=True).encode("utf-8"))
            handle.close()
            staging.replace(output_path)
        finally:
            staging.unlink(missing_ok=True)
    return schema
