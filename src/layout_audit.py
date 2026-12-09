"""Deterministic rendered-area layout audit for collisions and footer intrusions."""

from __future__ import annotations

from dataclasses import asdict, dataclass
import math
from pathlib import Path
import re

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.shapes.picture import Picture
from pptx.util import Emu

from .models import TemplateSchema
from .pptx_geometry import intersection_ratio, rotated_bounds, walk_slide_shapes

_FOOTER_NAME = re.compile(
    r"\b(?:logo|footer|page[ _-]?number|watermark|copyright)\b|商标|页脚|页码|水印|版权",
    re.I,
)
_FOOTNOTE_TEXT = re.compile(
    r"^(?:©|copyright\b|版权所有|仅供内部|数据(?:以|按)|abbreviations?\s*[:：]|缩略语\s*[:：])",
    re.I,
)
_EMU_PER_PT = 12700


@dataclass(frozen=True)
class LayoutIssue:
    page_number: int
    issue_type: str
    shape_id: int
    detail: str
    other_shape_id: int | None = None

    def to_dict(self) -> dict:
        return asdict(self)


def _is_hidden(shape) -> bool:
    try:
        c_nv_pr = shape._element._nvXxPr.cNvPr
        return c_nv_pr.get("hidden") in ("1", "true")
    except AttributeError:
        return False


def _visual_units(text: str) -> float:
    """Estimate character width in em-units (CJK/full-width ~1.0, ASCII/Latin ~0.55)."""
    units = 0.0
    for ch in text:
        if ord(ch) > 0x7F:
            units += 1.0
        elif ch.isspace():
            units += 0.35
        else:
            units += 0.55
    return units


def estimate_wrapped_lines(text: str, width_pt: float, font_pt: float) -> int:
    """Estimate wrapped line count for a string inside a box of given width and font size."""
    if not text:
        return 1
    effective_width = max(font_pt, width_pt)
    lines = 0
    for raw_line in text.splitlines() or [""]:
        if not raw_line.strip():
            lines += 1
            continue
        em_capacity = max(1.0, effective_width / max(6.0, font_pt))
        lines += max(1, math.ceil(_visual_units(raw_line) / em_capacity))
    return max(1, lines)


def _text_frame_font_pt(text_frame, default_pt: float = 14.0) -> float:
    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            if run.text.strip() and run.font.size is not None:
                return float(run.font.size.pt)
        if paragraph.font.size is not None:
            return float(paragraph.font.size.pt)
    return default_pt


def estimate_text_rendered_bounds(shape, bounds: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    """Estimate rendered bounding box of a text shape accounting for wrapping and rotation."""
    left, top, width, height = bounds
    if not shape.has_text_frame:
        return bounds
    text = shape.text_frame.text.strip()
    if not text:
        return bounds

    frame = shape.text_frame
    rot = abs(float(getattr(shape, "rotation", 0.0) or 0.0)) % 180.0
    is_vertical = 45.0 <= rot <= 135.0
    read_w = height if is_vertical else width
    read_h = width if is_vertical else height

    margin_x = int(frame.margin_left or 0) + int(frame.margin_right or 0)
    margin_y = int(frame.margin_top or 0) + int(frame.margin_bottom or 0)
    inner_w_pt = max(12.0, Emu(max(1, read_w - margin_x)).pt)
    font_pt = _text_frame_font_pt(frame, default_pt=14.0)

    total_lines = 0
    for paragraph in frame.paragraphs:
        p_text = paragraph.text
        if not p_text.strip() and len(frame.paragraphs) == 1:
            continue
        p_font = font_pt
        for run in paragraph.runs:
            if run.text.strip() and run.font.size is not None:
                p_font = float(run.font.size.pt)
                break
        if frame.word_wrap is False:
            total_lines += max(1, len(p_text.splitlines()) or 1)
        else:
            total_lines += estimate_wrapped_lines(p_text, inner_w_pt, p_font)

    est_read_h = max(read_h, round(total_lines * font_pt * 1.25 * _EMU_PER_PT) + margin_y)
    if est_read_h <= read_h:
        return bounds

    if is_vertical:
        # Expanded along horizontal slide axis when rotated ~90 deg
        cx = left + width / 2.0
        cy = top + height / 2.0
        return rotated_bounds((cx - read_w / 2.0, cy - est_read_h / 2.0, read_w, est_read_h), float(getattr(shape, "rotation", 0.0) or 0.0))
    return (left, top, width, est_read_h)


def estimate_table_rendered_bounds(shape, bounds: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    """Estimate actual rendered table height accounting for merged cells, fonts, and line wrapping."""
    left, top, width, height = bounds
    if not shape.has_table:
        return bounds
    table = shape.table
    num_rows = len(table.rows)
    num_cols = len(table.columns)
    if num_rows == 0 or num_cols == 0:
        return bounds

    col_widths = [int(col.width or 0) for col in table.columns]
    total_col_w = sum(col_widths)
    if total_col_w <= 0:
        col_widths = [max(1, width // num_cols)] * num_cols
    elif width > 0 and abs(total_col_w - width) > width * 0.05:
        scale = width / total_col_w
        col_widths = [max(1, round(w * scale)) for w in col_widths]

    row_heights = [max(int(row.height or 0), round(18 * _EMU_PER_PT)) for row in table.rows]
    spanned_demands: list[tuple[int, int, int]] = []

    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            if cell.is_spanned:
                continue
            span_w = max(1, min(cell.span_width if cell.is_merge_origin else 1, num_cols - c_idx))
            span_h = max(1, min(cell.span_height if cell.is_merge_origin else 1, num_rows - r_idx))
            cell_w = sum(col_widths[c_idx:c_idx + span_w])
            margin_x = int(cell.margin_left or 0) + int(cell.margin_right or 0)
            margin_y = int(cell.margin_top or 0) + int(cell.margin_bottom or 0)
            if margin_x == 0:
                margin_x = round(10 * _EMU_PER_PT)
            if margin_y == 0:
                margin_y = round(6 * _EMU_PER_PT)
            inner_w_pt = max(12.0, Emu(max(1, cell_w - margin_x)).pt)
            font_pt = _text_frame_font_pt(cell.text_frame, default_pt=11.0)
            text = cell.text_frame.text.strip()
            lines = estimate_wrapped_lines(text, inner_w_pt, font_pt) if text else 1
            needed_h = round(lines * font_pt * 1.3 * _EMU_PER_PT) + margin_y
            if span_h == 1:
                if needed_h > row_heights[r_idx]:
                    row_heights[r_idx] = needed_h
            else:
                spanned_demands.append((r_idx, span_h, needed_h))

    for r_idx, span_h, needed_h in spanned_demands:
        current = sum(row_heights[r_idx:r_idx + span_h])
        if needed_h > current:
            extra = math.ceil((needed_h - current) / span_h)
            for offset in range(span_h):
                row_heights[r_idx + offset] += extra

    est_height = max(height, sum(row_heights))
    return (left, top, width, est_height)


def _is_footer_shape(shape, bounds: tuple[int, int, int, int], slide_height: int) -> bool:
    _, top, _, shape_h = bounds
    if top < slide_height * 0.88:
        return False
    if shape.is_placeholder and shape.placeholder_format.type in (
        PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.DATE,
    ):
        return True
    if _FOOTER_NAME.search(shape.name or ""):
        return True
    if shape.has_text_frame:
        text = shape.text_frame.text.strip()
        if not text:
            return False
        font_pt = _text_frame_font_pt(shape.text_frame, default_pt=12.0)
        if font_pt <= 11.5 or _FOOTNOTE_TEXT.search(text) or shape_h <= slide_height * 0.08:
            return True
    if isinstance(shape, Picture) and shape_h <= slide_height * 0.12:
        return True
    return False


def _is_header_shape(
    shape,
    bounds: tuple[int, int, int, int],
    slide_height: int,
) -> bool:
    """Treat a shallow top rail as template chrome, not body content."""
    _, top, _, height = bounds
    return (
        top >= 0
        and top < slide_height * 0.08
        and top + height <= slide_height * 0.12
        and (shape.has_text_frame or isinstance(shape, Picture))
    )


def audit_pptx_layout(pptx_path: Path, schema: TemplateSchema | None = None) -> list[LayoutIssue]:
    """Audit rendered bounds of every slide for text-graphic collisions and footer intrusions."""
    prs = Presentation(pptx_path)
    slide_width = int(prs.slide_width)
    slide_height = int(prs.slide_height)
    bottom_tolerance = round(slide_height * 0.015)
    issues: list[LayoutIssue] = []

    for page_number, slide in enumerate(prs.slides, start=1):
        visible_shapes = [
            (shape, path, bounds)
            for shape, path, bounds in walk_slide_shapes(slide.shapes)
            if not _is_hidden(shape) and bounds[2] > 0 and bounds[3] > 0
        ]

        footer_shapes = [
            (shape, bounds)
            for shape, _, bounds in visible_shapes
            if _is_footer_shape(shape, bounds, slide_height)
        ]
        header_ids = {
            shape.shape_id
            for shape, _, bounds in visible_shapes
            if _is_header_shape(shape, bounds, slide_height)
        }
        footer_top = min((bounds[1] for _, bounds in footer_shapes), default=slide_height)
        footer_ids = {shape.shape_id for shape, _ in footer_shapes}

        text_boxes: list[tuple[object, tuple[int, int, int, int]]] = []
        graphics: list[tuple[object, tuple[int, int, int, int], str]] = []

        for shape, _, bounds in visible_shapes:
            if shape.shape_id in footer_ids or shape.shape_id in header_ids:
                continue
            if shape.has_table:
                rendered = estimate_table_rendered_bounds(shape, bounds)
                graphics.append((shape, rendered, "table"))
                bottom = rendered[1] + rendered[3]
                if footer_shapes and bottom > footer_top + bottom_tolerance:
                    issues.append(LayoutIssue(
                        page_number=page_number,
                        issue_type="table_footer_intrusion",
                        shape_id=shape.shape_id,
                        detail=f"第 {page_number} 页原生表格渲染末行进入页脚区域（预计底边超出页脚顶边）。",
                    ))
                elif bottom > slide_height + bottom_tolerance:
                    issues.append(LayoutIssue(
                        page_number=page_number,
                        issue_type="slide_bottom_overflow",
                        shape_id=shape.shape_id,
                        detail=f"第 {page_number} 页原生表格渲染高度超出页面底边。",
                    ))
            elif isinstance(shape, Picture):
                # Ignore full-bleed background pictures covering >85% of the slide
                if bounds[2] * bounds[3] < slide_width * slide_height * 0.85:
                    graphics.append((shape, bounds, "image"))
            elif shape.has_chart:
                graphics.append((shape, bounds, "chart"))
            elif shape.has_text_frame and shape.text_frame.text.strip():
                rendered = estimate_text_rendered_bounds(shape, bounds)
                text_boxes.append((shape, rendered))
                bottom = rendered[1] + rendered[3]
                if footer_shapes and rendered[1] < footer_top and bottom > footer_top + bottom_tolerance:
                    issues.append(LayoutIssue(
                        page_number=page_number,
                        issue_type="text_footer_intrusion",
                        shape_id=shape.shape_id,
                        detail=f"第 {page_number} 页文本框渲染区域进入页脚区域。",
                    ))
                elif bottom > slide_height + bottom_tolerance:
                    issues.append(LayoutIssue(
                        page_number=page_number,
                        issue_type="slide_bottom_overflow",
                        shape_id=shape.shape_id,
                        detail=f"第 {page_number} 页文本框渲染高度超出页面底边。",
                    ))

        for t_shape, t_bounds in text_boxes:
            for g_shape, g_bounds, g_kind in graphics:
                if t_shape.shape_id == g_shape.shape_id:
                    continue
                if intersection_ratio(t_bounds, g_bounds) >= 0.12:
                    kind_label = {"table": "表格", "image": "图片", "chart": "图表"}.get(g_kind, "图形")
                    issues.append(LayoutIssue(
                        page_number=page_number,
                        issue_type="text_graphic_collision",
                        shape_id=t_shape.shape_id,
                        other_shape_id=g_shape.shape_id,
                        detail=f"第 {page_number} 页文本框与{kind_label}存在渲染区域重叠。",
                    ))

    return issues
