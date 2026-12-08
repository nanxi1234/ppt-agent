"""Compile structured diagram specifications into native editable PowerPoint shapes."""

from __future__ import annotations

import re
from collections.abc import Sequence

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Pt

from src.models import DiagramSpec


def _rgb(value: str, fallback: str) -> RGBColor:
    match = re.fullmatch(r"#?([0-9a-fA-F]{6})", value.strip())
    return RGBColor.from_string((match.group(1) if match else fallback).upper())


def _luminance(color: RGBColor) -> float:
    return 0.2126 * color[0] + 0.7152 * color[1] + 0.0722 * color[2]


def _positions(
    kind: str,
    count: int,
    left: int,
    top: int,
    width: int,
    height: int,
    gap: int,
) -> list[tuple[int, int, int, int]]:
    if kind in {"horizontal_flow", "compare_columns"}:
        columns = count if kind == "horizontal_flow" else min(2, count)
        rows = 1 if kind == "horizontal_flow" else (count + 1) // 2
        cell_w = max(1, (width - gap * (columns - 1)) // columns)
        cell_h = max(1, (height - gap * (rows - 1)) // rows)
        return [
            (
                left + (index % columns) * (cell_w + gap),
                top + (index // columns) * (cell_h + gap),
                cell_w,
                cell_h,
            )
            for index in range(count)
        ]
    if kind == "matrix_2x2":
        cell_w = max(1, (width - gap) // 2)
        cell_h = max(1, (height - gap) // 2)
        return [
            (
                left + (index % 2) * (cell_w + gap),
                top + (index // 2) * (cell_h + gap),
                cell_w,
                cell_h,
            )
            for index in range(min(4, count))
        ]
    cell_h = max(1, (height - gap * (count - 1)) // count)
    return [(left, top + index * (cell_h + gap), width, cell_h) for index in range(count)]


def _add_arrow(slide, start, end, color: RGBColor) -> None:
    connector = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        start[0],
        start[1],
        end[0],
        end[1],
    )
    connector.line.color.rgb = color
    connector.line.width = Pt(2)
    connector.name = "Editable diagram connector"


def compile_diagram(
    slide,
    spec: DiagramSpec,
    bounds: Sequence[int],
    palette: Sequence[str] | None = None,
) -> list:
    """Draw a native diagram in the requested slide bounds."""
    left, top, width, height = (int(value) for value in bounds)
    colors = palette or ["#2855A3", "#4F8EF7", "#91B8EE", "#65758B"]
    gap = max(Emu(91440), min(width, height) // 18)
    placements = _positions(
        spec.kind,
        len(spec.items),
        left,
        top,
        width,
        height,
        gap,
    )

    if spec.kind == "horizontal_flow":
        for start, end in zip(placements, placements[1:]):
            x1 = start[0] + start[2]
            y1 = start[1] + start[3] // 2
            x2 = end[0]
            y2 = end[1] + end[3] // 2
            _add_arrow(slide, (x1, y1), (x2, y2), _rgb(colors[1], "4F8EF7"))
    elif spec.kind == "vertical_layers":
        for start, end in zip(placements, placements[1:]):
            x1 = start[0] + start[2] // 2
            y1 = start[1] + start[3]
            x2 = end[0] + end[2] // 2
            y2 = end[1]
            _add_arrow(slide, (x1, y1), (x2, y2), _rgb(colors[1], "4F8EF7"))

    shapes = []
    for index, (item, placement) in enumerate(zip(spec.items, placements)):
        x, y, item_w, item_h = placement
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Emu(x),
            Emu(y),
            Emu(item_w),
            Emu(item_h),
        )
        background = _rgb(colors[index % len(colors)], "2855A3")
        shape.fill.solid()
        shape.fill.fore_color.rgb = background
        shape.line.color.rgb = _rgb(colors[(index + 1) % len(colors)], "91B8EE")
        shape.line.width = Pt(1)
        shape.name = f"Editable diagram item {index + 1}"
        frame = shape.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.margin_left = Emu(91440)
        frame.margin_right = Emu(91440)
        frame.margin_top = Emu(64008)
        frame.margin_bottom = Emu(64008)
        title = frame.paragraphs[0]
        title.alignment = PP_ALIGN.CENTER
        title_run = title.add_run()
        title_run.text = item.title
        title_run.font.bold = True
        title_run.font.size = Pt(max(10, min(18, item_h / 12700 / 5)))
        title_run.font.color.rgb = (
            RGBColor(255, 255, 255) if _luminance(background) < 145 else RGBColor(30, 48, 73)
        )
        if item.detail:
            detail = frame.add_paragraph()
            detail.alignment = PP_ALIGN.CENTER
            detail.space_before = Pt(4)
            detail_run = detail.add_run()
            detail_run.text = item.detail
            detail_run.font.size = Pt(max(8, min(12, item_h / 12700 / 8)))
            detail_run.font.color.rgb = title_run.font.color.rgb
        shapes.append(shape)
    return shapes
