"""Place text that exceeds a native slot into available slots and pages."""

from collections.abc import Callable
from dataclasses import dataclass
import re

from .models import SlidePagePlan, SlotFill, TemplateSlideSchema, TemplateSlot, TextFill


class TextOverflowError(ValueError):
    """No native text slot can hold the next indivisible text fragment."""


_TITLE_ROLES = {"slide_title", "title", "cover_title", "section_title"}


def text_limit(slot: TemplateSlot) -> int | None:
    """Return the hard text capacity including the spec's 15 percent allowance."""
    return slot.max_chars * 115 // 100 if slot.max_chars is not None else None


def complete_title(title: str, limit: int, suffix: str = "") -> str:
    """Return a complete phrase or the strongest complete topic phrase, never an ellipsis."""
    base = re.sub(r"…+|\.{3,}", "", title).strip()
    base = re.sub(r"[（(]续\d*[)）]$", "", base).strip() or base
    preferred = f"{base}{suffix}"
    if len(preferred) <= limit:
        return preferred
    candidates = []
    for part in re.split(r"[：:；;。]", base):
        part = part.strip(" ，,、")
        if part:
            candidates.append(part)
    for part in re.split(r"[，,、]", base):
        part = part.strip(" ：:；;。")
        if part:
            candidates.append(part)
    candidates.append(re.sub(r"[（(][^）)]*[）)]", "", base).strip())
    compressed = (
        base.replace("大模型强化学习", "强化学习")
        .replace("强化学习激发", "强化学习")
        .replace("大模型推理能力", "推理能力")
        .replace("推理能力提升", "推理能力")
    )
    candidates.append(compressed)
    keys = (
        ("强化学习", "强化学习"),
        ("多阶段训练", "多阶段训练"),
        ("训练流程", "训练数据与流程"),
        ("评测", "评测结果"),
        ("结论", "结论与展望"),
        ("局限", "研究局限"),
    )
    candidates.extend(value for key, value in keys if key in base)
    for candidate in candidates:
        value = f"{candidate}{suffix}"
        if candidate and len(value) <= limit:
            return value
    fallback = "研究结果"
    return (fallback[:max(1, limit - len(suffix))] + suffix)[:limit]


def _take(
    paragraphs: tuple[str, ...], slot: TemplateSlot, cut: Callable[[str, int], int],
) -> tuple[list[str], tuple[str, ...]]:
    budget = text_limit(slot)
    taken: list[str] = []
    for index, paragraph in enumerate(paragraphs):
        if slot.max_bullets is not None and len(taken) >= slot.max_bullets:
            return taken, paragraphs[index:]
        if budget is not None and len(paragraph) > budget:
            if taken:
                return taken, paragraphs[index:]
            end = cut(paragraph, budget)
            if not 0 < end <= budget:
                return taken, paragraphs[index:]
            return [paragraph[:end]], (paragraph[end:], *paragraphs[index + 1:])
        taken.append(paragraph)
        if budget is not None:
            budget -= len(paragraph)
    return taken, ()


@dataclass(frozen=True)
class _Pending:
    slot: TemplateSlot
    paragraphs: tuple[str, ...]


def _is_title(slot: TemplateSlot) -> bool:
    return slot.role in _TITLE_ROLES


def _role_rank(candidate: TemplateSlot, target: TemplateSlot) -> int:
    if candidate.slot_id == target.slot_id:
        return 3
    if candidate.role == target.role:
        return 2
    return int(_is_title(candidate) == _is_title(target))


def _place(
    template: TemplateSlideSchema,
    pending: list[_Pending],
    existing: dict[str, SlotFill],
    cut: Callable[[str, int], int],
    whole_slots: list[TemplateSlot],
) -> tuple[dict[str, SlotFill], list[_Pending], tuple[int, int]]:
    fills = existing.copy()
    remaining: list[_Pending] = []
    occupied = {
        slot_id for slot_id, fill in fills.items()
        if not isinstance(fill, TextFill) or any(fill.paragraphs)
    }
    total_chars = same_role_chars = 0
    for index, item in enumerate(pending):
        paragraphs = item.paragraphs
        reserved = {other.slot.slot_id for other in pending[index + 1:]}
        candidates = [
            slot for slot in template.slots
            if slot.slot_type == "text" and slot.slot_id not in occupied | reserved
            and _is_title(slot) == _is_title(item.slot)
            and (slot.role not in {"citation", "glossary"} or slot.role == item.slot.role)
        ]
        while paragraphs and candidates:
            attempts = [(slot, *_take(paragraphs, slot, cut)) for slot in candidates]
            if any(_is_title(slot) == _is_title(item.slot) and (
                text_limit(slot) is None or text_limit(slot) >= len(paragraphs[0])
            ) for slot in whole_slots):
                attempts = [attempt for attempt in attempts if attempt[1] and attempt[1][0] == paragraphs[0]]
            # Short labels may hold a whole paragraph, but should never become an arbitrary fragment of a larger box.
            original_limit = text_limit(item.slot) or len(paragraphs[0])
            attempts = [attempt for attempt in attempts if (
                text_limit(attempt[0]) is None or text_limit(attempt[0]) >= min(original_limit, len(paragraphs[0]))
            )]
            if not attempts:
                break
            slot, taken, after = max(attempts, key=lambda attempt: (
                not attempt[2], bool(attempt[1]) and attempt[1][0] == paragraphs[0],
                bool(attempt[1]), _role_rank(attempt[0], item.slot),
            ))
            if not taken:
                break
            candidates.remove(slot)
            fills[slot.slot_id] = TextFill(paragraphs=taken)
            occupied.add(slot.slot_id)
            count = sum(map(len, taken))
            total_chars += count
            if _role_rank(slot, item.slot):
                same_role_chars += count
            paragraphs = after
        if paragraphs:
            remaining.append(_Pending(item.slot, paragraphs))
    return fills, remaining, (total_chars, same_role_chars)


def _add_context_title(
    template: TemplateSlideSchema,
    fills: dict[str, SlotFill],
    title: str,
    continuation_index: int = 1,
) -> None:
    if not title or any(_is_title(slot) and slot.slot_id in fills for slot in template.slots):
        return
    base = re.sub(r"[（(]续\d*[)）]$", "", title.strip()).strip() or title.strip()
    suffix = "（续）" if continuation_index <= 1 else f"（续{continuation_index}）"
    for slot in template.slots:
        if slot.slot_type != "text" or not _is_title(slot):
            continue
        limit = text_limit(slot)
        if limit is None:
            fills[slot.slot_id] = TextFill(paragraphs=[f"{base}{suffix}"])
            return
        fills[slot.slot_id] = TextFill(paragraphs=[complete_title(base, limit, suffix)])
        return


def place_text_overflow(
    initial: SlidePagePlan,
    template: TemplateSlideSchema,
    layouts: list[TemplateSlideSchema],
    overflow: list[tuple[str, TextFill]],
    title: str,
    *,
    cut: Callable[[str, int], int],
    keep_whole_paragraphs: bool = False,
) -> list[SlidePagePlan]:
    """Retain the original fills and paginate exact overflow text with native slots."""
    slots = {slot.slot_id: slot for slot in template.slots if slot.slot_type == "text"}
    pending: list[_Pending] = []
    for slot_id, fill in overflow:
        if slot_id not in slots:
            raise TextOverflowError(f"无法找到需要拆分页的文本槽位 {slot_id}")
        paragraphs = tuple(paragraph for paragraph in fill.paragraphs if paragraph.strip())
        if paragraphs:
            pending.append(_Pending(slots[slot_id], paragraphs))
    if not pending:
        return [initial]

    choices = [template, *(
        layout for layout in layouts if layout.usable and layout.template_slide_index != template.template_slide_index
    )]
    whole_slots = [slot for layout in choices for slot in layout.slots if slot.slot_type == "text"
                   and slot.role not in {"citation", "glossary"}] if keep_whole_paragraphs else []
    fills, pending, _ = _place(template, pending, initial.slot_fills, cut, whole_slots)
    pages = [initial.model_copy(update={"slot_fills": fills})]
    repeat_title = not any(_is_title(slots[slot_id]) for slot_id, _ in overflow)
    while pending:
        attempts = [(_place(layout, pending, {}, cut, whole_slots), layout) for layout in choices]
        (fills, after, score), layout = max(attempts, key=lambda result: result[0][2])
        if score[0] == 0:
            slot_id = pending[0].slot.slot_id
            raise TextOverflowError(f"槽位 {slot_id} 的完整数字、日期或单位无法放入任何可用文本框，请使用容量更大的模板槽位")
        if repeat_title:
            _add_context_title(layout, fills, title, continuation_index=len(pages))
        pages.append(SlidePagePlan(
            page_number=initial.page_number + len(pages), template_slide_index=layout.template_slide_index,
            rationale=initial.rationale, slot_fills=fills,
        ))
        pending = after
    if len(pages) > 1 and not any(
        not isinstance(fill, TextFill) or any(fill.paragraphs) for fill in pages[0].slot_fills.values()
    ):
        return [
            page.model_copy(update={"page_number": initial.page_number + index})
            for index, page in enumerate(pages[1:])
        ]
    return pages
