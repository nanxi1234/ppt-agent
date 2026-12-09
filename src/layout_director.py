"""Deterministic page-direction pass inspired by PPT Master.

The template analyzer tells us what a page *can* contain.  It does not decide
whether that page is a good carrier for the content.  This module makes the
page job explicit before the visual renderer runs: structural covers and
dividers stay structural, evidence pages get a page-sized visual slot, and
parallel text gets a layout with matching card/column capacity.

The rules are deliberately deterministic.  A model can propose a page, but it
must not be allowed to turn a cover into a content page or place a chart into
a four-card thumbnail slot.
"""

from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Iterable

from .models import (
    ImageFill,
    SlidePagePlan,
    SlidePlan,
    SourceBundle,
    TableFill,
    TemplateSchema,
    TemplateSlideSchema,
    TemplateSlot,
    TextFill,
)
from .text_overflow import complete_title, text_limit


_TITLE_ROLES = frozenset({"slide_title", "title", "cover_title", "section_title"})
_STRUCTURAL_LAYOUTS = frozenset({"cover", "toc", "agenda", "closing", "section_divider"})
_GENERIC_TITLES = frozenset({
    "研究结果", "核心内容", "研究背景", "核心方法", "实验", "结论", "结果",
    "方法", "背景", "引言", "绪论", "总结", "研究进展", "汇报内容",
})
_META_TITLE = re.compile(
    r"^(?:保留|覆盖|展示|强调|聚焦|说明|介绍|呈现|总结|对比|分析)"
    r"(?:关键证据|核心方法|核心结论|关键结果|关键流程|重点|方法|结果|背景|结论)?[：:]\s*"
)
_SENTENCE_END = re.compile(r"(?<=[。！？；!?;])\s*|[。！？；!?;]")
_CONTINUATION = re.compile(r"\s*[（(]续\d*[)）]\s*$")


@dataclass(frozen=True)
class _Block:
    slot: TemplateSlot
    paragraphs: tuple[str, ...]

    @property
    def text(self) -> str:
        return "\n".join(self.paragraphs)

    @property
    def chars(self) -> int:
        return len(re.sub(r"\s+", "", self.text))


def _is_title(slot: TemplateSlot) -> bool:
    return slot.role in _TITLE_ROLES


def _is_body_slot(slot: TemplateSlot) -> bool:
    return (
        slot.writable
        and slot.slot_type == "text"
        and not _is_title(slot)
        and slot.role not in {"navigation_item", "page_number", "footer", "citation", "glossary"}
        and slot.slot_role not in {"page_number", "navigation_item"}
    )


def _text_blocks(page: SlidePagePlan, layout: TemplateSlideSchema) -> list[_Block]:
    by_id = {slot.slot_id: slot for slot in layout.slots}
    blocks = []
    for slot_id, fill in page.slot_fills.items():
        slot = by_id.get(slot_id)
        if (
            slot is not None
            and isinstance(fill, TextFill)
            and _is_body_slot(slot)
            and any(part.strip() for part in fill.paragraphs)
        ):
            blocks.append(_Block(slot, tuple(part.strip() for part in fill.paragraphs if part.strip())))
    return blocks


def _title_fill(page: SlidePagePlan, layout: TemplateSlideSchema) -> TextFill | None:
    by_id = {slot.slot_id: slot for slot in layout.slots}
    for slot_id, fill in page.slot_fills.items():
        if (
            isinstance(fill, TextFill)
            and by_id.get(slot_id) is not None
            and _is_title(by_id[slot_id])
            and any(part.strip() for part in fill.paragraphs)
        ):
            return fill
    return None


def _clean_title(text: str) -> str:
    value = re.sub(r"\s+", " ", text or "").strip(" ，,。.;；")
    value = _META_TITLE.sub("", value).strip(" ，,。.;；")
    value = re.sub(r"^(?:关键证据|核心方法|核心结论|关键结果|关键流程|重点)[：:]\s*", "", value)
    return _CONTINUATION.sub("", value).strip(" ，,。.;；")


def _first_sentence(text: str) -> str:
    parts = [part.strip(" ，,。.;；") for part in _SENTENCE_END.split(text) if part.strip()]
    return parts[0] if parts else text.strip(" ，,。.;；")


def _shorten_phrase(text: str, limit: int = 28) -> str:
    value = _first_sentence(text)
    if len(value) <= limit:
        return value
    for delimiter in ("：", ":", "，", ",", "、"):
        if delimiter in value:
            candidate = value.split(delimiter, 1)[0].strip()
            if 3 <= len(candidate) <= limit:
                return candidate
    return value[:limit].rstrip(" ，,、：:；;")


def normalize_title(
    page: SlidePagePlan,
    layout: TemplateSlideSchema,
) -> str:
    """Choose a concise page title without inventing a new claim."""
    existing = _title_fill(page, layout)
    current = _clean_title(" / ".join(existing.paragraphs) if existing else "")
    blocks = _text_blocks(page, layout)
    fallback = _clean_title(page.rationale)
    candidates: list[str] = []
    if current and current not in _GENERIC_TITLES:
        candidates.append(current)
    # Card headings and panel headings are usually the strongest page-level
    # phrase already grounded in the source, so prefer them over body prose.
    for block in blocks:
        role = block.slot.role.casefold()
        if any(token in role for token in ("heading", "title", "label")):
            candidates.append(_clean_title(_first_sentence(block.text)))
    for block in blocks:
        candidates.append(_clean_title(_first_sentence(block.text)))
    if fallback and not re.search(r"(?:这一页|本页|展示|说明|保留|覆盖|简短呈现|一句话)", fallback):
        candidates.append(fallback)

    for candidate in candidates:
        if not candidate:
            continue
        value = _shorten_phrase(candidate)
        if (
            value
            and value not in _GENERIC_TITLES
            and not value.startswith(("保留", "覆盖", "展示", "强调"))
            and len(value) >= 2
        ):
            return value
    return "研究结果"


def _title_for_layout(
    title: str,
    layout: TemplateSlideSchema,
) -> dict[str, TextFill]:
    slot = next(
        (
            candidate for candidate in layout.slots
            if candidate.writable and candidate.slot_type == "text" and _is_title(candidate)
        ),
        None,
    )
    if slot is None:
        return {}
    limit = text_limit(slot)
    value = title
    if limit is not None and len(value) > limit:
        phrases = [
            part.strip(" ，,、：:；;。")
            for part in re.split(r"[，,：:；;。]|在|的|与|和|及", value)
            if part.strip(" ，,、：:；;。")
        ]
        value = next(
            (part for part in sorted(phrases, key=len, reverse=True) if 3 <= len(part) <= limit),
            "",
        )
        if not value:
            completed = complete_title(title, limit)
            value = completed if completed not in _GENERIC_TITLES else title[:limit].rstrip(" ，,、：:；;")
    return {slot.slot_id: TextFill(paragraphs=[value])}


def _content_slots(layout: TemplateSlideSchema) -> list[TemplateSlot]:
    return sorted(
        (slot for slot in layout.slots if _is_body_slot(slot)),
        key=lambda slot: (
            slot.bounds_emu[1] if slot.bounds_emu else 0,
            slot.bounds_emu[0] if slot.bounds_emu else 0,
            slot.slot_id,
        ),
    )


def _heading_slots(layout: TemplateSlideSchema) -> list[TemplateSlot]:
    return [
        slot for slot in _content_slots(layout)
        if any(token in f"{slot.role} {slot.slot_role or ''}".casefold()
               for token in ("heading", "card_title", "panel_title", "layer_"))
    ]


def _body_text_slots(layout: TemplateSlideSchema) -> list[TemplateSlot]:
    return [
        slot for slot in _content_slots(layout)
        if slot.slot_role == "body_slot"
        or any(token in slot.role.casefold() for token in ("_body", "description", "body"))
    ]


def _image_slots(layout: TemplateSlideSchema) -> list[TemplateSlot]:
    return [
        slot for slot in layout.slots
        if slot.writable and slot.slot_type == "image" and slot.role != "logo"
    ]


def _table_slots(layout: TemplateSlideSchema) -> list[TemplateSlot]:
    return [slot for slot in layout.slots if slot.writable and slot.slot_type == "table"]


def _slot_area(slot: TemplateSlot) -> int:
    if slot.bounds_emu:
        return int(slot.bounds_emu[2]) * int(slot.bounds_emu[3])
    return int((slot.width_in or 0) * 914400) * int((slot.height_in or 0) * 914400)


def _image_area(layout: TemplateSlideSchema) -> int:
    return max((_slot_area(slot) for slot in _image_slots(layout)), default=0)


def _has_table(page: SlidePagePlan) -> bool:
    return bool(page.chart_table) or any(
        isinstance(fill, TableFill) and (fill.headers or fill.rows)
        for fill in page.slot_fills.values()
    )


def _has_image(page: SlidePagePlan) -> bool:
    return any(isinstance(fill, ImageFill) for fill in page.slot_fills.values())


def _text_chars(blocks: Iterable[_Block]) -> int:
    return sum(block.chars for block in blocks)


def _visual_is_small(
    source: TemplateSlideSchema,
    page: SlidePagePlan,
) -> bool:
    if not (_has_image(page) or _has_table(page)):
        return False
    image_area = _image_area(source)
    table_area = max((_slot_area(slot) for slot in _table_slots(source)), default=0)
    largest = max(image_area, table_area)
    # A chart or paper figure has to earn enough page area to be readable.
    return largest < int(3.0 * 914400 * 2.2 * 914400)


def _source_needs_remap(
    page: SlidePagePlan,
    source: TemplateSlideSchema,
    blocks: list[_Block],
) -> bool:
    if page.page_number == 1 and source.layout_type == "cover":
        return False
    if source.layout_type == "closing":
        return False
    if source.layout_type in {"cover", "section_divider"}:
        return bool(blocks or _has_image(page) or _has_table(page))
    if source.layout_type == "one_column" and (
        len(blocks) >= 2 or _text_chars(blocks) >= 36 or _visual_is_small(source, page)
    ):
        return True
    if _visual_is_small(source, page):
        return True
    if len(blocks) > max(1, len(_content_slots(source))):
        return True
    return False


def _layout_score(
    layout: TemplateSlideSchema,
    page: SlidePagePlan,
    blocks: list[_Block],
) -> tuple[int, int, int]:
    """Score a target by its page job, not by template order."""
    image_count = sum(isinstance(fill, ImageFill) for fill in page.slot_fills.values())
    has_chart = page.visual_route == "sandbox_chart" or page.chart_table is not None
    has_table = _has_table(page)
    if not has_table and _table_slots(layout):
        return (-10**6, 0, 0)
    if (
        not image_count
        and not has_chart
        and not has_table
        and layout.layout_type in {"hub_4node", "kpi_3donut"}
    ):
        # These pages carry large sample rings/KPI scaffolds in many decks.
        # They are only safe when an explicit visual/diagram fills them.
        return (-10**6, 0, 0)
    if not image_count and not has_chart and not has_table and _image_slots(layout):
        # A text-only page should not reserve a large picture well.
        return (-10**6, 0, 0)
    if image_count or has_chart:
        image_area = _image_area(layout)
        if image_area <= 0:
            return (-10**9, 0, 0)
        # Favor one generous evidence field over four thumbnail slots.
        return (
            4 if layout.visual_archetype == "image_with_commentary" else 2,
            image_area,
            len(_content_slots(layout)),
        )
    if has_table:
        table_area = max((_slot_area(slot) for slot in _table_slots(layout)), default=0)
        if table_area <= 0:
            return (-10**9, 0, 0)
        return (
            4 if layout.layout_type in {"table_page", "chart_with_commentary"} else 1,
            table_area,
            len(_content_slots(layout)),
        )
    if not blocks:
        return (-10**8, 0, 0)
    count = len(blocks)
    if count >= 4:
        role_bonus = 5 if "four" in layout.layout_type or "three" in layout.layout_type else 0
    elif count == 3:
        role_bonus = 5 if "three" in layout.layout_type or layout.visual_archetype == "three_visual_cards" else 0
    elif count == 2:
        role_bonus = 4 if layout.layout_type in {"two_column", "vs_comparison"} else 0
    else:
        role_bonus = 2 if layout.layout_type in {"one_column", "left_text_right_image", "image_with_commentary"} else 0
    capacity = sum(text_limit(slot) or 0 for slot in _content_slots(layout))
    fit = min(capacity, max(0, _text_chars(blocks))) if capacity else 0
    paired = (
        min(len(_heading_slots(layout)), len(_body_text_slots(layout)), count)
        if _heading_slots(layout) and _body_text_slots(layout)
        else 0
    )
    return (role_bonus + paired, -abs(len(_content_slots(layout)) - count), fit)


def _target_layout(
    page: SlidePagePlan,
    schema: TemplateSchema,
    blocks: list[_Block],
) -> TemplateSlideSchema | None:
    candidates = [
        layout for layout in schema.slides
        if layout.usable and layout.layout_type not in _STRUCTURAL_LAYOUTS
        and any(candidate.writable and _is_title(candidate) for candidate in layout.slots)
    ]
    if not candidates:
        return None
    scored = sorted(
        candidates,
        key=lambda layout: (
            _layout_score(layout, page, blocks),
            -layout.template_slide_index,
        ),
        reverse=True,
    )
    return scored[0] if scored and _layout_score(scored[0], page, blocks)[0] > -10**8 else None


def _clip_text(text: str, limit: int | None) -> str:
    if limit is None or len(text) <= limit:
        return text
    value = _first_sentence(text)
    if len(value) <= limit:
        return value
    return value[:limit].rstrip(" ，,、：:；;")


def _map_blocks(
    blocks: list[_Block],
    target: TemplateSlideSchema,
) -> dict[str, TextFill]:
    target_slots = _content_slots(target)
    if not target_slots:
        return {}
    arranged: list[_Block] = []
    for block in blocks:
        if (
            len(block.paragraphs) > 1
            and len(blocks) + len(block.paragraphs) - 1 <= len(target_slots)
            and all(8 <= len(part) <= 120 for part in block.paragraphs)
        ):
            arranged.extend(_Block(block.slot, (part,)) for part in block.paragraphs)
        else:
            sentences = [
                part.strip(" ，,。.;；")
                for part in _SENTENCE_END.split(block.text)
                if part.strip(" ，,。.;；")
            ]
            if (
                len(block.paragraphs) == 1
                and 2 <= len(sentences) <= len(target_slots) - len(arranged)
                and all(8 <= len(part) <= 120 for part in sentences)
            ):
                arranged.extend(_Block(block.slot, (part,)) for part in sentences)
            else:
                arranged.append(block)
    headings = sorted(_heading_slots(target), key=lambda slot: (
        slot.bounds_emu[1] if slot.bounds_emu else 0,
        slot.bounds_emu[0] if slot.bounds_emu else 0,
        slot.slot_id,
    ))
    bodies = sorted(_body_text_slots(target), key=lambda slot: (
        slot.bounds_emu[1] if slot.bounds_emu else 0,
        slot.bounds_emu[0] if slot.bounds_emu else 0,
        slot.slot_id,
    ))
    if headings and bodies and len(arranged) <= min(len(headings), len(bodies)):
        card_fills: dict[str, TextFill] = {}
        for block, heading, body in zip(arranged, headings, bodies):
            heading_text = _clip_text(_shorten_phrase(block.text), text_limit(heading))
            body_text = block.text.strip()
            if heading_text and body_text.startswith(heading_text):
                body_text = body_text[len(heading_text):].lstrip(" ：:，,。.;；")
            if len(body_text) < 8:
                body_text = ""
            card_fills[heading.slot_id] = TextFill(paragraphs=[heading_text])
            if body_text:
                card_fills[body.slot_id] = TextFill(
                    paragraphs=[_clip_text(body_text, text_limit(body))]
                )
        return card_fills
    fills: dict[str, TextFill] = {}
    unused = target_slots.copy()
    for block in arranged:
        if not unused:
            break
        matching = next(
            (
                candidate for candidate in unused
                if candidate.role == block.slot.role or candidate.slot_role == block.slot.slot_role
            ),
            None,
        )
        slot = matching or unused[0]
        unused.remove(slot)
        paragraphs = [
            _clip_text(part, text_limit(slot))
            for part in block.paragraphs
            if part.strip()
        ]
        fills[slot.slot_id] = TextFill(paragraphs=paragraphs)
    if arranged and len(arranged) > len(target_slots):
        # Preserve the remaining evidence in the widest available text slot
        # instead of silently discarding it.
        widest = max(target_slots, key=lambda slot: text_limit(slot) or 0)
        existing = fills.get(widest.slot_id, TextFill())
        remaining = [
            _clip_text(block.text, text_limit(widest))
            for block in arranged[len(target_slots):]
        ]
        fills[widest.slot_id] = TextFill(paragraphs=[*existing.paragraphs, *remaining])
    return fills


def _map_visuals(
    page: SlidePagePlan,
    target: TemplateSlideSchema,
) -> tuple[dict[str, object], TableFill | None, str]:
    fills: dict[str, object] = {}
    image_slots = sorted(_image_slots(target), key=_slot_area, reverse=True)
    table_slots = sorted(_table_slots(target), key=_slot_area, reverse=True)
    table = page.chart_table
    image_fill = next(
        (
            fill for fill in page.slot_fills.values()
            if isinstance(fill, ImageFill)
        ),
        None,
    )
    source_table = next(
        (
            fill for fill in page.slot_fills.values()
            if isinstance(fill, TableFill) and (fill.headers or fill.rows)
        ),
        None,
    )
    if table is None and page.visual_route == "sandbox_chart":
        table = source_table

    if image_fill is not None and image_slots:
        fills[image_slots[0].slot_id] = image_fill
    elif table is None and table_slots:
        if source_table is not None:
            table = source_table
            fills[table_slots[0].slot_id] = source_table
    route = page.visual_route
    if table is not None and image_slots:
        route = "sandbox_chart"
    elif image_fill is not None:
        route = "paper_figure"
    elif table_slots and table is not None:
        route = "native_table_or_chart"
    return fills, table, route


def _remap_page(
    page: SlidePagePlan,
    schema: TemplateSchema,
    source: TemplateSlideSchema,
    target: TemplateSlideSchema,
) -> SlidePagePlan:
    blocks = _text_blocks(page, source)
    title = normalize_title(page, source)
    fills: dict[str, object] = _title_for_layout(title, target)
    fills.update(_map_blocks(blocks, target))
    visuals, chart_table, route = _map_visuals(
        page, target,
    )
    fills.update(visuals)
    return page.model_copy(update={
        "template_slide_index": target.template_slide_index,
        "layout_archetype": target.visual_archetype,
        "rationale": title,
        "visual_route": route,
        "slot_fills": fills,
        "chart_table": chart_table,
    })


def _normalize_page_title(
    page: SlidePagePlan,
    layout: TemplateSlideSchema,
) -> SlidePagePlan:
    title = normalize_title(page, layout)
    fills = dict(page.slot_fills)
    fills.update(_title_for_layout(title, layout))
    return page.model_copy(update={"rationale": title, "slot_fills": fills})


def _remove_empty_pages(
    plan: SlidePlan,
    schema: TemplateSchema,
) -> SlidePlan:
    layouts = {layout.template_slide_index: layout for layout in schema.slides}
    pages = []
    for index, page in enumerate(plan.slides):
        layout = layouts[page.template_slide_index]
        if index == 0 or layout.layout_type in {"cover", "agenda", "closing", "toc"}:
            pages.append(page)
            continue
        blocks = _text_blocks(page, layout)
        has_visual = any(
            isinstance(fill, (ImageFill, TableFill)) for fill in page.slot_fills.values()
        ) or page.chart_table is not None
        text = " ".join(block.text for block in blocks)
        if not has_visual and _text_chars(blocks) < 12 and not re.search(r"\d", text):
            continue
        pages.append(page)
    return plan.model_copy(update={
        "slides": [
            page.model_copy(update={"page_number": number})
            for number, page in enumerate(pages, 1)
        ],
    })


def direct_slide_layouts(
    plan: SlidePlan,
    schema: TemplateSchema,
    bundle: SourceBundle | None = None,
    warnings: list[str] | None = None,
) -> SlidePlan:
    """Give each page a carrier that matches its content and page job."""
    body_layouts = [
        layout for layout in schema.slides
        if layout.usable and layout.layout_type not in _STRUCTURAL_LAYOUTS
    ]
    if len(body_layouts) < 2:
        # With a single possible carrier there is no layout decision to make.
        # Preserve the planner's exact overflow/pagination behavior.
        return plan
    layouts = {layout.template_slide_index: layout for layout in schema.slides}
    pages: list[SlidePagePlan] = []
    changed = 0
    for page in plan.slides:
        source = layouts.get(page.template_slide_index)
        if source is None:
            pages.append(page)
            continue
        blocks = _text_blocks(page, source)
        target = _target_layout(page, schema, blocks)
        if target is not None and _source_needs_remap(page, source, blocks):
            pages.append(_remap_page(page, schema, source, target))
            changed += 1
        else:
            pages.append(_normalize_page_title(page, source))
    result = plan.model_copy(update={"slides": pages})
    result = _remove_empty_pages(result, schema)
    if changed and warnings is not None:
        warnings.append(
            f"版式导演已将 {changed} 页重新匹配到更合适的页面载体，"
            "避免封面/章节页承载正文和图表缩成缩略图。"
        )
    return result
