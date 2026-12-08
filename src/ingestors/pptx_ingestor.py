"""Extract editable evidence and retain the layout of side-by-side slide content."""

import re
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.shapes.picture import Picture

from ..llm_client import ModelError
from ..models import MediaUnderstanding
from ..pptx_geometry import walk_slide_shapes
from ..prompts.media_understanding import PPTX_FIGURE_PROMPT
from .base import BaseIngestor, IngestContext
from .image_ingestor import vision_payload

Bounds = tuple[int, int, int, int]
_DATA_CELL = re.compile(r"\d+\s*[(（]\s*\d+(?:[.．]\d+)?\s*%?\s*[)）]")


@dataclass(frozen=True)
class _Block:
    bounds: Bounds
    lane: str
    text: str


def _is_title(shape) -> bool:
    return shape.is_placeholder and shape.placeholder_format.type in (
        PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE
    )


def _lane(bounds: Bounds, slide_width: int) -> str:
    left, _, width, _ = bounds
    middle = slide_width / 2
    if left + width <= middle + slide_width * 0.045 and left + width / 2 < middle:
        return "左栏"
    if left >= middle - slide_width * 0.045 and left + width / 2 > middle:
        return "右栏"
    return ""


def _has_parallel_evidence(shapes, width: int) -> bool:
    anchors: dict[str, list[tuple[int, int]]] = {"左栏": [], "右栏": []}
    for shape, _, bounds in shapes:
        _, top, box_width, height = bounds
        lane = _lane(bounds, width)
        if lane and box_width >= width * 0.12 and (shape.has_table or isinstance(shape, Picture)):
            anchors[lane].append((top, top + height))
    return any(
        min(left_end, right_end) > max(left_start, right_start)
        for left_start, left_end in anchors["左栏"]
        for right_start, right_end in anchors["右栏"]
    )


def _layout_text(blocks: list[_Block], parallel: bool) -> list[str]:
    if not parallel:
        return [block.text for block in blocks]
    bottom_of_columns = max(block.bounds[1] + block.bounds[3] for block in blocks if block.lane)
    intro, footer = [], []
    for block in blocks:
        if not block.lane:
            (footer if block.bounds[1] >= bottom_of_columns else intro).append(block)

    def ordered(items: list[_Block]) -> list[str]:
        return [block.text for block in sorted(items, key=lambda item: item.bounds[1])]

    text = ordered(intro)
    for lane in ("左栏", "右栏"):
        contents = ordered([block for block in blocks if block.lane == lane])
        if contents:
            text.extend([f"### {lane}", *contents])
    if footer:
        text.extend(["### 全页注释", *ordered(footer)])
    return text


def _table_contents(table) -> tuple[list[str], list[list[str]]]:
    rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
    for index, row in enumerate(table.rows):
        for column, cell in enumerate(row.cells):
            if cell.is_merge_origin and cell.span_width == 1:
                for later in rows[index + 1:index + cell.span_height]:
                    if not later[column]:
                        later[column] = rows[index][column]
    if not rows:
        return [], []
    # Some slides use an inline label/value matrix, with the first metric in row one.
    starts_with_data = not table.first_row and len(rows) > 1 and all(
        row and _DATA_CELL.fullmatch(row[-1]) for row in rows[:2]
    )
    return ([], rows) if starts_with_data else (rows[0], rows[1:])


def _picture_context(data: bytes, ctx: IngestContext, location: str) -> str:
    try:
        with Image.open(BytesIO(data)) as image:
            payload, mime = vision_payload(image, data)
        result = ctx.client.complete(
            PPTX_FIGURE_PROMPT, MediaUnderstanding, kind="vlm", image=payload, mime_type=mime,
        )
        return result.content_markdown.strip()
    except (ModelError, OSError, ValueError) as exc:
        ctx.warn(f"{location} 的原图已保留，视觉识别未完成（{type(exc).__name__}）")
        return ""


class PptxIngestor(BaseIngestor):
    source_type = "pptx"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        presentation = Presentation(path)
        has_vision = ctx.client.available("vlm")
        inspected = {image.image_id for image in ctx.bundle.images if image.visual_context}
        for index, slide in enumerate(presentation.slides, 1):
            page = f"{path.stem} · 第 {index} 页"
            shapes = list(walk_slide_shapes(slide.shapes))
            parallel = _has_parallel_evidence(shapes, presentation.slide_width)
            blocks: list[_Block] = []
            image_ids: list[str] = []
            table_ids: list[str] = []
            title = ""
            fallback_title = ""
            for shape, _, bounds in shapes:
                try:
                    lane = _lane(bounds, presentation.slide_width) if parallel and not _is_title(shape) else ""
                    location = f"{page} · {lane} · {shape.name}" if lane else f"{page} · {shape.name}"
                    if shape.has_text_frame:
                        text = shape.text_frame.text.strip()
                        if text:
                            blocks.append(_Block(bounds, lane, text))
                            first_line = text.splitlines()[0]
                            if not title and _is_title(shape):
                                title = first_line
                            elif (
                                not fallback_title
                                and not shape.is_placeholder
                                and bounds[1] < presentation.slide_height / 3
                                and len(first_line) <= 120
                            ):
                                fallback_title = first_line
                    if shape.has_table:
                        headers, rows = _table_contents(shape.table)
                        if headers or rows:
                            table_id = ctx.add_table(location, headers, rows)
                            table_ids.append(table_id)
                            blocks.append(_Block(bounds, lane, f"[表格 {table_id}：{location}]"))
                    if isinstance(shape, Picture):
                        data = shape.image.blob
                        image_id = ctx.add_image(data, caption=location)
                        if image_id:
                            image_ids.append(image_id)
                            blocks.append(_Block(bounds, lane, f"[图片：{image_id}]"))
                            if has_vision and image_id not in inspected:
                                inspected.add(image_id)
                                description = _picture_context(data, ctx, location)
                                if description:
                                    ctx.add_image(data, visual_context=description)
                except Exception as exc:
                    ctx.warn(f"{page} 图形 {shape.shape_id} 提取失败（{type(exc).__name__}）")
            contents = _layout_text(blocks, parallel and any(block.lane for block in blocks))
            try:
                if slide.has_notes_slide:
                    notes = slide.notes_slide.notes_text_frame
                    if notes is not None and notes.text.strip():
                        contents.append(f"### 演讲者备注\n{notes.text.strip()}")
            except Exception as exc:
                ctx.warn(f"{page} 演讲者备注提取失败（{type(exc).__name__}）")
            title = title or fallback_title
            ctx.add_section(
                f"{page} · {title}" if title else page,
                "\n\n".join(contents),
                table_ids=table_ids,
                image_ids=image_ids,
            )
