"""Create an editable preview directly from source excerpts and native assets."""

from pathlib import Path

from .models import (
    ImageFill, SlidePagePlan, SlidePlan, SlotFill, SourceBundle, TableFill,
    TemplateSchema, TemplateSlideSchema, TemplateSlot, TextFill,
)
from .planner import _cut, _TITLE_ROLE

MAX_LOCAL_PAGES = 14
MAX_TABLE_PAGES = 4
MAX_IMAGE_PAGES = 4


class LocalPreviewError(ValueError):
    """The uploaded source material could not be paired with a template slot."""


def _budget(slot: TemplateSlot) -> int:
    return slot.max_chars or max(1, len(slot.sample_text))


def _slots(slide: TemplateSlideSchema, kind: str) -> list[TemplateSlot]:
    return [slot for slot in slide.slots if slot.slot_type == kind]


def _text_slots(slide: TemplateSlideSchema) -> list[TemplateSlot]:
    text_slots = _slots(slide, "text")
    return [slot for slot in text_slots if slot.role not in _TITLE_ROLE] or text_slots


def _take(text: str, slot: TemplateSlot) -> tuple[list[str], str]:
    paragraphs: list[str] = []
    budget = _budget(slot)
    text = text.lstrip()
    for _ in range(slot.max_bullets or 1):
        if not text or budget < 1:
            break
        line, _, _ = text.partition("\n")
        end = _cut(line, budget)
        if end > budget:
            break  # A whole numeric value does not fit this slot.
        part = line[:end].strip()
        if part:
            paragraphs.append(part)
            budget -= len(part)
        text = text[end:].lstrip()
    return paragraphs, text


def _title_fill(slide: TemplateSlideSchema, title: str, exclude=()) -> dict[str, SlotFill]:
    for slot in _slots(slide, "text"):
        if slot.role in _TITLE_ROLE and slot.slot_id not in exclude:
            paragraphs, _ = _take(title, slot)
            return {slot.slot_id: TextFill(paragraphs=paragraphs)} if paragraphs else {}
    return {}


def _text_layouts(slides: list[TemplateSlideSchema]) -> list[TemplateSlideSchema]:
    return sorted(
        (slide for slide in slides if _text_slots(slide)),
        key=lambda slide: (
            any(slot.role not in _TITLE_ROLE for slot in _text_slots(slide)),
            -sum(slot.slot_type != "text" for slot in slide.slots),
            sum(_budget(slot) for slot in _text_slots(slide)),
        ),
        reverse=True,
    )


def _table_layout(slides: list[TemplateSlideSchema], width: int, has_header: bool, has_rows: bool):
    choices = [
        (slide, slot) for slide in slides for slot in _slots(slide, "table")
        if slot.max_rows is None or slot.max_rows > int(has_header and has_rows)
    ]
    return max(choices, key=lambda item: (
        min(width, item[1].max_cols or width), item[1].max_rows or 30,
    ), default=None)


def plan_local_preview(schema: TemplateSchema, bundle: SourceBundle) -> SlidePlan:
    """Fill compatible template slots without making a model or network request."""
    slides = [slide for slide in schema.slides if slide.usable]
    pages: list[SlidePagePlan] = []
    source_records = {source.source_id: source for source in bundle.sources}
    used_tables: set[str] = set()
    used_images: set[str] = set()
    capped = False

    def add(slide: TemplateSlideSchema, title: str, fills: dict[str, SlotFill]) -> None:
        nonlocal capped
        if len(pages) >= MAX_LOCAL_PAGES:
            capped = True
            return
        pages.append(SlidePagePlan(
            page_number=len(pages) + 1, template_slide_index=slide.template_slide_index,
            rationale=title, slot_fills=fills,
        ))

    table_pages = 0
    for table in bundle.tables:
        if len(pages) >= MAX_LOCAL_PAGES:
            capped = True
            break
        if table_pages >= MAX_TABLE_PAGES:
            capped = True
            break
        width = max(map(len, [table.headers, *table.rows]))
        if not width:
            continue
        choice = _table_layout(slides, width, bool(table.headers), bool(table.rows))
        if choice is None:
            continue
        slide, slot = choice
        columns = slot.max_cols or width
        rows_per_page = (slot.max_rows or 30) - bool(table.headers)
        # Preserve original column order, including columns beyond one slide's width.
        for first_column in range(0, width, columns):
            last_column = first_column + columns
            headers = table.headers[first_column:last_column]
            table_rows = [row[first_column:last_column] for row in table.rows]
            batches = [
                table_rows[n:n + rows_per_page]
                for n in range(0, len(table_rows), rows_per_page)
            ] if table_rows else [[]]
            for batch in batches:
                if len(pages) >= MAX_LOCAL_PAGES:
                    capped = True
                    break
                if table_pages >= MAX_TABLE_PAGES:
                    capped = True
                    break
                fills = _title_fill(slide, table.title)
                fills[slot.slot_id] = TableFill(headers=headers, rows=batch)
                add(slide, table.title, fills)
                table_pages += 1
            if capped:
                break
        used_tables.add(table.table_id)

    image_slots = [(slide, slot) for slide in slides for slot in _slots(slide, "image")]
    image_pages = 0
    for image in bundle.images:
        if len(pages) >= MAX_LOCAL_PAGES:
            capped = True
            break
        if image_pages >= MAX_IMAGE_PAGES:
            capped = True
            break
        if not image_slots:
            break
        slide, slot = min(image_slots, key=lambda item: abs((item[1].aspect_ratio or image.aspect_ratio) - image.aspect_ratio))
        source = source_records.get(image.source_id)
        title = image.caption or (Path(source.origin).stem if source else "")
        fills = _title_fill(slide, title)
        fills[slot.slot_id] = ImageFill(image_id=image.image_id, fit_mode="contain")
        add(slide, title, fills)
        image_pages += 1
        used_images.add(image.image_id)

    text_layouts = _text_layouts(slides)
    longest_slot = max((_budget(slot) for slide in text_layouts for slot in _text_slots(slide)), default=0)
    for section in bundle.sections:
        if len(pages) >= MAX_LOCAL_PAGES:
            capped = True
            break
        source = source_records.get(section.source_id)
        if source and (
            (source.source_type == "spreadsheet" and used_tables.intersection(section.related_table_ids))
            or (source.source_type == "image" and used_images.intersection(section.related_image_ids))
        ):
            continue  # The asset already shows the table or image displayed by this section.
        text = section.content_markdown.strip()
        while text and text_layouts:
            if len(pages) >= MAX_LOCAL_PAGES:
                capped = True
                break
            for slide in text_layouts:
                remaining = text
                fills = {}
                for slot in _text_slots(slide):
                    paragraphs, remaining = _take(remaining, slot)
                    if paragraphs:
                        fills[slot.slot_id] = TextFill(paragraphs=paragraphs)
                if fills:
                    fills.update(_title_fill(slide, section.title, fills))
                    add(slide, section.title, fills)
                    text = remaining
                    break
            else:
                # Omit an atomic value only if it cannot fit any compatible slot.
                text = text[_cut(text, longest_slot):].lstrip()

    if not pages:
        raise LocalPreviewError("上传资料中没有可放入模板文本、表格或图片槽位的内容")
    if capped:
        bundle.warnings.append(
            f"本地预览最多生成 {MAX_LOCAL_PAGES} 页，超出部分未纳入本次预览。"
        )
    return SlidePlan(deck_title=next((page.rationale for page in pages if page.rationale), "资料预览"), slides=pages)
