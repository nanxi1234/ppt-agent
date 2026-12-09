"""Inject PPT Master SVG output into an existing PowerPoint slide slot.

Adapted for local slot injection from:
https://github.com/hugohe3/ppt-master

The vendored compiler and this adapter are distributed under the upstream MIT
license in ``core/vendor/ppt_master/LICENSE``.
"""

from __future__ import annotations

import logging
import math
import re
import sys
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT


LOGGER = logging.getLogger(__name__)
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_VENDOR_ROOT = Path(__file__).resolve().parent / "vendor" / "ppt_master"
if str(_VENDOR_ROOT) not in sys.path:
    sys.path.append(str(_VENDOR_ROOT))

from svg_to_pptx.drawingml.converter import convert_svg_to_slide_shapes  # noqa: E402


class SVGInjectionError(RuntimeError):
    """Raised when an SVG cannot be compiled into a usable slide group."""


def _replace_theme_colors(svg_content: str, theme_palette: dict | None) -> str:
    palette = {
        str(key): str(value)
        for key, value in (theme_palette or {}).items()
        if value
    }
    default = palette.get("accent1", "#2855A3")
    pattern = re.compile(
        r"\{\{\s*(accent1|accent2|accent3|dk1|dk2|lt1|lt2)\s*\}\}"
        r"|var\(\s*--\s*(accent1|accent2|accent3|dk1|dk2|lt1|lt2)\s*\)",
        re.I,
    )

    def replace(match: re.Match) -> str:
        key = (match.group(1) or match.group(2)).lower()
        return palette.get(key, default)

    return pattern.sub(replace, svg_content).replace("currentColor", default)


def _xml_children(sp_tree) -> list:
    return [
        child
        for child in sp_tree
        if etree.QName(child).localname in {"sp", "cxnSp", "grpSp", "pic"}
    ]


def _node_bounds(nodes: list, fallback: tuple[int, int, int, int]):
    boxes = []
    for node in nodes:
        xfrm = node.find(f".//{{{_A_NS}}}xfrm")
        if xfrm is None:
            continue
        off = xfrm.find(f"{{{_A_NS}}}off")
        ext = xfrm.find(f"{{{_A_NS}}}ext")
        if off is None or ext is None:
            continue
        try:
            x, y = int(off.get("x")), int(off.get("y"))
            width, height = int(ext.get("cx")), int(ext.get("cy"))
        except (TypeError, ValueError):
            continue
        if width > 0 and height > 0:
            boxes.append((x, y, width, height))
    if not boxes:
        return fallback
    left = min(box[0] for box in boxes)
    top = min(box[1] for box in boxes)
    right = max(box[0] + box[2] for box in boxes)
    bottom = max(box[1] + box[3] for box in boxes)
    return left, top, right - left, bottom - top


_SVG_LENGTH = re.compile(
    r"^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*([a-z%]*)\s*$",
    re.I,
)


def _svg_length(value: str | None, fallback: int = 100) -> int:
    match = _SVG_LENGTH.fullmatch(value or "")
    if match is None:
        return fallback
    number = float(match.group(1))
    unit = match.group(2).lower()
    factors = {
        "": 1,
        "px": 1,
        "pt": 96 / 72,
        "pc": 16,
        "in": 96,
        "cm": 96 / 2.54,
        "mm": 96 / 25.4,
    }
    if unit == "%":
        return fallback
    return max(1, int(round(number * factors.get(unit, 1))))


def _viewbox(svg_content: str) -> tuple[int, int, int, int]:
    root = etree.fromstring(svg_content.encode("utf-8"))
    raw = root.get("viewBox", "")
    values = re.split(r"[\s,]+", raw.strip())
    if len(values) == 4:
        try:
            return tuple(int(round(float(value))) for value in values)
        except ValueError:
            pass
    width = _svg_length(root.get("width"))
    height = _svg_length(root.get("height"))
    return 0, 0, width, height


def _expand_small_canvas(svg_content: str, minimum: int = 96) -> str:
    """Expand tiny icon canvases to the converter's minimum slide range."""
    root = etree.fromstring(svg_content.encode("utf-8"))
    x, y, width, height = _viewbox(svg_content)
    if width >= minimum and height >= minimum:
        return svg_content
    scale = minimum / max(1, min(width, height))
    new_width = max(minimum, math.ceil(width * scale))
    new_height = max(minimum, math.ceil(height * scale))
    wrapper = etree.Element(
        "svg",
        nsmap={None: "http://www.w3.org/2000/svg"},
    )
    wrapper.set("width", str(new_width))
    wrapper.set("height", str(new_height))
    wrapper.set("viewBox", f"0 0 {new_width} {new_height}")
    group = etree.SubElement(wrapper, "g")
    group.set(
        "transform",
        f"translate({-x * scale:.6f} {-y * scale:.6f}) scale({scale:.6f})",
    )
    for attribute, value in root.attrib.items():
        if etree.QName(attribute).localname not in {
            "width", "height", "viewBox", "preserveAspectRatio",
        }:
            group.set(attribute, value)
    for child in root:
        group.append(deepcopy(child))
    return etree.tostring(wrapper, encoding="unicode")


def _migrate_relationships(slide, nodes: list, media_files, rel_entries) -> None:
    remapped = {}
    for entry in rel_entries:
        old_id = entry.get("id")
        rel_type = entry.get("type", "")
        target = entry.get("target", "")
        if not old_id:
            continue
        if rel_type == RT.IMAGE:
            data = media_files.get(Path(target).name)
            if data is None:
                LOGGER.warning("SVG image relationship %s has no media payload", old_id)
                continue
            _, new_id = slide.part.get_or_add_image_part(BytesIO(data))
            remapped[old_id] = new_id
        elif entry.get("target_mode") == "External":
            remapped[old_id] = slide.part.rels.get_or_add_ext_rel(rel_type, target)
        else:
            LOGGER.warning(
                "Unsupported SVG relationship %s (%s) was removed",
                old_id,
                rel_type,
            )
    for node in nodes:
        for element in node.iter():
            for attribute, value in list(element.attrib.items()):
                if not attribute.startswith(f"{{{_R_NS}}}"):
                    continue
                new_value = remapped.get(value)
                if new_value:
                    element.set(attribute, new_value)
                else:
                    element.attrib.pop(attribute, None)


def _new_group(slide, nodes: list, child_bounds: tuple[int, int, int, int], target_bounds, group_name: str):
    src_x, src_y, src_w, src_h = child_bounds
    left, top, width, height = (int(value) for value in target_bounds)
    scale = min(width / max(1, src_w), height / max(1, src_h))
    placed_w = max(1, round(src_w * scale))
    placed_h = max(1, round(src_h * scale))
    placed_x = left + (width - placed_w) // 2
    placed_y = top + (height - placed_h) // 2

    group = etree.Element(f"{{{_P_NS}}}grpSp")
    nv = etree.SubElement(group, f"{{{_P_NS}}}nvGrpSpPr")
    c_nv_pr = etree.SubElement(nv, f"{{{_P_NS}}}cNvPr")
    c_nv_pr.set("id", "1")
    c_nv_pr.set("name", group_name)
    etree.SubElement(nv, f"{{{_P_NS}}}cNvGrpSpPr")
    etree.SubElement(nv, f"{{{_P_NS}}}nvPr")
    group_props = etree.SubElement(group, f"{{{_P_NS}}}grpSpPr")
    xfrm = etree.SubElement(group_props, f"{{{_A_NS}}}xfrm")
    etree.SubElement(
        xfrm, f"{{{_A_NS}}}off", x=str(placed_x), y=str(placed_y)
    )
    etree.SubElement(
        xfrm, f"{{{_A_NS}}}ext", cx=str(placed_w), cy=str(placed_h)
    )
    etree.SubElement(
        xfrm, f"{{{_A_NS}}}chOff", x=str(src_x), y=str(src_y)
    )
    etree.SubElement(
        xfrm, f"{{{_A_NS}}}chExt", cx=str(src_w), cy=str(src_h)
    )
    for node in nodes:
        group.append(deepcopy(node))

    used_ids = [
        int(value)
        for value in slide.shapes._spTree.xpath(".//p:cNvPr/@id")
        if str(value).isdigit()
    ]
    next_id = max(used_ids, default=1) + 1
    for c_nv in group.iter(f"{{{_P_NS}}}cNvPr"):
        c_nv.set("id", str(next_id))
        next_id += 1
    return group


def inject_svg_into_slide_slot(
    slide,
    svg_content: str,
    left_emu: int,
    top_emu: int,
    width_emu: int,
    height_emu: int,
    theme_palette: dict | None = None,
    group_name: str = "EditableDiagramGroup",
) -> int:
    """Compile SVG to native DrawingML and inject it as one grouped slot."""
    if width_emu <= 0 or height_emu <= 0:
        raise ValueError("SVG target slot must have positive width and height")
    try:
        themed = _replace_theme_colors(svg_content, theme_palette)
        themed = _expand_small_canvas(themed)
        fallback = _viewbox(themed)
        with TemporaryDirectory(prefix="ppt-agent-svg-") as temp:
            root = Path(temp)
            source = root / "slot.svg"
            source.write_text(themed, encoding="utf-8")
            slide_xml, media_files, rel_entries, _, _, _ = (
                convert_svg_to_slide_shapes(
                    source,
                    resource_root=root,
                    slide_num=1,
                    slide_count=1,
                    native_objects=False,
                    promote_background=False,
                )
            )
        xml_root = etree.fromstring(slide_xml.encode("utf-8"))
        sp_tree = xml_root.find(
            f"{{{_P_NS}}}cSld/{{{_P_NS}}}spTree"
        )
        if sp_tree is None:
            raise ValueError("converted SVG did not contain a shape tree")
        nodes = []
        for child in _xml_children(sp_tree):
            c_nv = child.find(f".//{{{_P_NS}}}cNvPr")
            name = (c_nv.get("name", "") if c_nv is not None else "").lower()
            if "background" in name:
                continue
            nodes.append(child)
        if not nodes:
            raise SVGInjectionError("converted SVG did not contain any drawable shapes")
        child_bounds = _node_bounds(nodes, fallback)
        _migrate_relationships(slide, nodes, media_files, rel_entries)
        group = _new_group(
            slide,
            nodes,
            child_bounds,
            (left_emu, top_emu, width_emu, height_emu),
            group_name,
        )
        slide.shapes._spTree.append(group)
        return len(nodes)
    except Exception as exc:
        LOGGER.warning(
            "SVG slot injection failed: %s: %s",
            type(exc).__name__,
            str(exc)[:300],
        )
        if isinstance(exc, SVGInjectionError):
            raise
        raise SVGInjectionError(
            f"SVG 转换失败（{type(exc).__name__}: {str(exc)[:300]}）"
        ) from exc
