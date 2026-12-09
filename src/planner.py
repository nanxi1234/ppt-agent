"""Plan editable slides in two stages and enforce template and source constraints."""

from collections import Counter, defaultdict
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from itertools import groupby, takewhile
import json
import re

from .llm_client import ModelClient, ModelError
from .distiller import DocumentDistiller
from .models import (
    ImageAsset, ImageFill, NarrativePlanReview, Outline, OutlinePage,
    SlidePagePlan, SlidePlan, SlotFill, SourceBundle, SourceSection, SourceSummary, TableAsset,
    TableFill, TemplateSchema, TemplateSlideSchema, TemplateSlot, TextFill,
)
from .prompts.planning import (
    FILL_PROMPT, GROUNDING_PROMPT, NARRATIVE_EDIT_PROMPT, OUTLINE_PROMPT, REWRITE_PROMPT,
    SUMMARY_PROMPT,
)
from .evidence import (
    analyze_coverage, check_trial_correspondence, compact_evidence_map, extract_page_evidence,
)
from .layout_director import direct_slide_layouts
from .pptx_geometry import material_overlap
from .text_overflow import complete_title, place_text_overflow, text_limit
from .visual_pipeline import decorate_plan


class PlanningError(ValueError):
    """The provided materials or model output could not produce a valid slide plan."""


_ASCII_WIDTH = str.maketrans({
    **{codepoint: codepoint - 0xFEE0 for codepoint in range(0xFF01, 0xFF5F)},
    ord("−"): ord("-"), ord("￥"): ord("¥"),
})
_HSPACE = r"[ \t\u00a0\u2009\u202f\u3000]"
_GROUP_SEPARATOR = r"[,\u00a0\u2009\u202f]"
_UNITS = (
    r"[%‰]|个百分点|万亿元|亿元人民币|亿元|千万元|万元人民币|万元|人民币|美元|欧元|"
    r"千瓦时|公里|千米|千克|小时|分钟|秒钟|个月|亿|万|元|年|月|日|天|人|例|组|家|次|件|吨|倍|"
    r"(?:GB|MB|KB|GHz|MHz|kWh|kW|mg/kg|mg/dL|mg/mL|mg/L|ng/mL|mmol/L|"
    r"µg|μg|mg|kg|g|km|ms|mL|dL|L|bps|years?|months?|weeks?|days?|hours?|minutes?|seconds?)(?![A-Za-z])"
)
_YEAR = r"(?:19|20)\d{2}"
_MONTH = r"(?:0?[1-9]|1[0-2])"
_DAY = r"(?:0?[1-9]|[12]\d|3[01])"
_YEAR_MONTH = rf"{_YEAR}{_HSPACE}*[-/.]{_HSPACE}*{_MONTH}"
_DATE_OR_TIME = (
    rf"{_YEAR_MONTH}{_HSPACE}*[-/.]{_HSPACE}*{_DAY}(?!\d)"
    rf"|{_YEAR}{_HSPACE}*年{_HSPACE}*{_MONTH}{_HSPACE}*月(?:{_HSPACE}*{_DAY}{_HSPACE}*日)?"
    rf"|{_YEAR_MONTH}{_HSPACE}*月"
    rf"|{_YEAR_MONTH}(?!\d|{_HSPACE}*(?:{_UNITS}))"
    r"|\d{1,2}:\d{2}(?::\d{2})?"
)
_QUALIFIER_MEANING = {
    "<=": "≤", ">=": "≥", "<": "<", ">": ">", "≤": "≤", "≥": "≥", "≈": "约", "≠": "≠",
    "大约": "约", "约": "约", "不超过": "≤", "不少于": "≥", "不低于": "≥",
    "低于": "<", "小于": "<", "高于": ">", "大于": ">",
}
_QUALIFIER = "(?:" + "|".join(_QUALIFIER_MEANING) + ")"
_QUANTITY = re.compile(
    rf"(?:{_QUALIFIER}{_HSPACE}*)?(?:{_DATE_OR_TIME}|"
    rf"(?:(?<!\d)[+\-]{_HSPACE}*)?(?:[¥$€£]{_HSPACE}*)?"
    rf"(?:\d{{1,3}}(?:{_GROUP_SEPARATOR}\d{{3}})+|\d+)(?:\.\d+)?(?:e[+\-]?\d+)?"
    rf"(?:{_HSPACE}*(?:{_UNITS}))?)", re.IGNORECASE,
)
_DECIMAL = re.compile(r"\d+\.\d+")
_MONTH_DURATION = re.compile(r"(?<=\d)(?:个月|months?)$", re.IGNORECASE)
_DATES_AND_TIMES = re.compile(_DATE_OR_TIME, re.IGNORECASE)
_BREAK = re.compile(r"\n+|[。！？；.!?;]\s*|\s+")
_SENTENCE_SPLIT = re.compile(r"(?<=[。！？；!?;])|(?<=\.)\s+|\n+")
_TITLE_ROLE = {"slide_title", "title", "cover_title", "section_title"}
_NON_CONTENT_SLOT_ROLES = {"badge_or_index", "page_number", "closing_text", "navigation_item"}
_METRIC_ONLY = re.compile(
    r"^[+\-−]?\d+(?:\.\d+)?(?:\s*(?:%|‰|个月|月|年|天|例|人|项|倍|mg|kg|mL|GB|MB|ms))?$",
    re.I,
)
_PAGINATION = re.compile(r"\s*(?:\(([1-9]\d*/[1-9]\d*)\)|（([1-9]\d*/[1-9]\d*)）)$")
_HR_INTERVAL = re.compile(
    r"\bHR\s*[=:：]?\s*(?P<estimate>\d+(?:\.\d+)?)\s*[(（]\s*(?:95\s*%\s*CI\s*)?"
    r"(?P<lower>\d+(?:\.\d+)?)\s*[,，–—-]\s*(?P<upper>\d+(?:\.\d+)?)\s*[)）]", re.IGNORECASE,
)
_UNBREAKABLE = re.compile(
    _HR_INTERVAL.pattern + r"|\([1-9]\d*/[1-9]\d*\)|(?:" + _QUANTITY.pattern + r")(?:\s*[~–—至]\s*(?:"
    + _QUANTITY.pattern + r"))?", re.IGNORECASE,
)


def numeric_facts(text: str) -> set[str]:
    """Return comparable source numbers, dates, times, and common units."""
    text = re.sub(r"(?m)^\s*\d+[.)、]\s+", "", text.translate(_ASCII_WIDTH))
    facts = set()
    for match in _QUANTITY.finditer(text):
        value = re.sub(_HSPACE, "", match.group()).replace(",", "")
        qualifier = re.match(_QUALIFIER, value)
        prefix = ""
        if qualifier:
            prefix = _QUALIFIER_MEANING[qualifier.group()]
            value = value[qualifier.end():]
        if _DATES_AND_TIMES.fullmatch(value) is None:
            value = _DECIMAL.sub(lambda amount: amount.group().rstrip("0").rstrip("."), value, count=1)
            value = _MONTH_DURATION.sub("月", value)
        facts.add(prefix + value)
    return facts


def _prompt(instruction: str, data: dict) -> str:
    return f"{instruction}\n\n{json.dumps(data, ensure_ascii=False, separators=(',', ':'))}"


def _cut(text: str, limit: int) -> int:
    """Prefer a nearby sentence or word boundary while retaining whole numbers."""
    if len(text) <= limit:
        return len(text)
    protected = list(takewhile(lambda match: match.start() < limit, _UNBREAKABLE.finditer(text.translate(_ASCII_WIDTH))))

    def safe(end: int) -> bool:
        return not any(match.start() < end < match.end() for match in protected)

    ends = [match.end() for match in _BREAK.finditer(text, limit // 2, limit) if safe(match.end())]
    if ends:
        return ends[-1]
    for match in protected:
        start, stop = match.span()
        if start < limit < stop:
            return start or stop
    return limit


def _chunks(text: str, limit: int):
    while text:
        end = _cut(text, limit)
        yield text[:end]
        text = text[end:]


def _image_reference(image: ImageAsset) -> dict:
    return image.model_dump(include={"image_id", "source_id", "caption", "vlm_description", "aspect_ratio", "visual_context"})


def _source_context(bundle: SourceBundle, client: ModelClient, limit: int) -> dict:
    table_index = [
        {
            **table.model_dump(exclude={"rows"}), "row_count": len(table.rows),
            "sample_rows": table.rows if len(table.rows) <= 8 else [*table.rows[:4], *table.rows[-4:]],
        }
        for table in bundle.tables
    ]
    images = [_image_reference(image) for image in bundle.images]
    groups = defaultdict(list)
    for section in bundle.sections:
        groups[section.source_id].append(section.content_markdown)
    for table, listed in zip(bundle.tables, table_index):
        preview = "\n".join(" | ".join(row) for row in [table.headers, *listed["sample_rows"]] if row)
        groups[table.source_id].append(f"{table.title}\n{table.summary}\n{preview}")
    for image in bundle.images:
        groups[image.source_id].append(f"{image.caption}\n{image.vlm_description}\n{image.visual_context}")
    context = {
        "sections": [section.model_dump() for section in bundle.sections],
        "tables": table_index,
        "images": images,
    }
    if sum(len(text) for group in groups.values() for text in group) <= limit:
        return context

    source_texts = {source_id: "\n\n".join(parts) for source_id, parts in groups.items()}
    total_chars = sum(map(len, source_texts.values()))
    jobs = [
        (source_id, chunk)
        for source_id, text in source_texts.items()
        for chunk in _chunks(text, limit)
    ]

    def summarize(job: tuple[str, str]) -> tuple[str, str]:
        source_id, text = job
        target = max(1, int(len(text) * (limit / total_chars)))
        if len(text) > limit:
            raise PlanningError("单个事实超过 MAX_CONTEXT_CHARS，无法安全压缩资料")
        result = client.complete(_prompt(SUMMARY_PROMPT, {
            "source_id": source_id, "target_chars": target, "content_markdown": text,
        }), SourceSummary).content_markdown.strip()
        original_facts = numeric_facts(text)
        result_facts = numeric_facts(result)
        if result_facts - original_facts:
            result = ""
        missing = original_facts - numeric_facts(result)
        if missing:
            evidence = "\n".join(sorted(missing))
            if len(evidence) + 2 > target:
                evidence = evidence[:target]
                result = ""
            reserve = len(evidence) + (2 if evidence else 0)
            summary_budget = max(0, target - reserve)
            result = result[:summary_budget].rstrip()
            result = "\n\n".join(part for part in (result, "数值证据：\n" + evidence if evidence else "") if part)
        if not result:
            result = text[:target]
        return source_id, result[:target]

    compressed = defaultdict(list)
    with ThreadPoolExecutor(max_workers=min(8, len(jobs))) as pool:
        for source_id, text in pool.map(summarize, jobs):
            compressed[source_id].append(text)
    summaries = {source_id: "\n\n".join(parts) for source_id, parts in compressed.items()}
    if sum(map(len, summaries.values())) > limit:
        raise PlanningError("压缩后资料仍超出 MAX_CONTEXT_CHARS，继续删减会丢失原始事实")
    return {
        "sections": [section.model_dump(exclude={"content_markdown"}) for section in bundle.sections],
        "tables": [dict(table, summary="", sample_rows=[]) for table in table_index],
        "images": [dict(image, caption="", vlm_description="", visual_context="") for image in images],
        "source_summaries": summaries,
    }


def _capacity(slide: TemplateSlideSchema) -> int:
    return sum(
        slot.max_chars or 0 for slot in slide.slots
        if slot.writable and slot.slot_type == "text" and slot.role not in ("citation", "glossary")
        and slot.slot_role not in _NON_CONTENT_SLOT_ROLES
    )


def _visual_overlap(first: TemplateSlot, second: TemplateSlot) -> bool:
    return bool(first.bounds_emu and second.bounds_emu and material_overlap(first.bounds_emu, second.bounds_emu))


def _layout_overlaps(slide: TemplateSlideSchema) -> list[list[str]]:
    visuals = [slot for slot in slide.slots if slot.slot_type in ("table", "image")]
    return [[slot.slot_id, other.slot_id] for index, slot in enumerate(visuals)
            for other in visuals[index + 1:] if _visual_overlap(slot, other)]


def _planning_layouts(schema: TemplateSchema) -> list[TemplateSlideSchema]:
    usable = [slide for slide in schema.slides if slide.usable and slide.layout_type != "closing"]
    if not schema.layout_revision:
        return usable
    clean = [slide for slide in usable if not slide.read_only_elements and not _layout_overlaps(slide)]
    all_kinds = {slot.slot_type for slide in usable for slot in slide.slots}
    clean_kinds = {slot.slot_type for slide in clean for slot in slide.slots}
    if clean_kinds != all_kinds:
        clean += [slide for slide in usable if slide not in clean and any(
            slot.slot_type in all_kinds - clean_kinds for slot in slide.slots
        )]
    return clean or usable


def _table_fits(source: TableAsset, slot: TemplateSlot) -> bool:
    width = max(map(len, [source.headers, *source.rows]))
    height = len(source.rows) + bool(source.headers)
    return (slot.max_cols is None or width <= slot.max_cols) and (slot.max_rows is None or height <= slot.max_rows)


def _fit_layout_tables(slide: TemplateSlideSchema, sources: list[TableAsset]) -> bool:
    free = [slot for slot in slide.slots if slot.slot_type == "table"]
    for source in sorted(sources, key=lambda table: (max(map(len, [table.headers, *table.rows])), len(table.rows)), reverse=True):
        slot = min((candidate for candidate in free if _table_fits(source, candidate)), default=None,
                   key=lambda item: ((item.max_rows or 999) * (item.max_cols or 999)))
        if slot is None:
            return False
        free = [other for other in free if other is not slot and not _visual_overlap(other, slot)]
    return True


def _compact_title(title: str, slot: TemplateSlot) -> TextFill:
    limit = text_limit(slot)
    if limit is None or len(title) <= limit:
        return TextFill(paragraphs=[title])
    suffix = _PAGINATION.search(title)
    suffix_text = suffix.group().strip() if suffix else ""
    base = _PAGINATION.sub("", title).strip()
    return TextFill(paragraphs=[complete_title(base, limit, suffix_text)])


def _separate_visuals(plan: SlidePlan, layouts: list[TemplateSlideSchema], warnings: list[str] | None) -> SlidePlan:
    by_index = {layout.template_slide_index: layout for layout in layouts}
    pages = []
    for page in plan.slides:
        layout = by_index[page.template_slide_index]
        slots = {slot.slot_id: slot for slot in layout.slots}
        retained = page.slot_fills.copy()
        placed = []
        deferred = []
        for kind in (TableFill, ImageFill):
            for key, fill in list(page.slot_fills.items()):
                if not isinstance(fill, kind) or (isinstance(fill, TableFill) and not (fill.headers or fill.rows)):
                    continue
                slot = slots[key]
                if any(_visual_overlap(slot, other) for other in placed):
                    deferred.append((slot, retained.pop(key)))
                else:
                    placed.append(slot)
        number = len(pages) + 1
        pages.append(page.model_copy(update={"page_number": number, "slot_fills": retained}))
        if not deferred:
            continue
        title = next((fill.paragraphs[0] for key, fill in retained.items()
                      if slots[key].role in _TITLE_ROLE and isinstance(fill, TextFill) and fill.paragraphs), plan.deck_title)
        for original_slot, fill in deferred:
            rows = len(fill.rows) + bool(fill.headers) if isinstance(fill, TableFill) else 0
            cols = max(map(len, [fill.headers, *fill.rows])) if isinstance(fill, TableFill) else 0
            candidates = []
            for alternative in layouts:
                heading = next((slot for slot in alternative.slots if slot.role in _TITLE_ROLE), None)
                for slot in alternative.slots:
                    if slot.slot_type != fill.type or (heading and _visual_overlap(slot, heading)):
                        continue
                    if rows and ((slot.max_rows is not None and slot.max_rows < rows)
                                 or (slot.max_cols is not None and slot.max_cols < cols)):
                        continue
                    area = slot.bounds_emu[2] * slot.bounds_emu[3] if slot.bounds_emu else 0
                    candidates.append((int(heading is not None), area, alternative, heading, slot))
            _, _, alternative, heading, target = max(candidates, key=lambda candidate: candidate[:2],
                                                      default=(0, 0, layout, None, original_slot))
            fills: dict[str, SlotFill] = {target.slot_id: fill}
            if heading:
                fills[heading.slot_id] = _compact_title(title + ("（图）" if isinstance(fill, ImageFill) else "（表）"), heading)
            pages.append(SlidePagePlan(page_number=len(pages) + 1, template_slide_index=alternative.template_slide_index,
                                       rationale=page.rationale, slot_fills=fills))
        if warnings is not None:
            warnings.append(f"第 {number} 页有重叠的图表，已将 {len(deferred)} 项移到独立页面。")
    return plan.model_copy(update={"slides": pages})


@dataclass
class _Page:
    title: str
    slide: TemplateSlideSchema
    rationale: str
    sections: list[SourceSection]
    tables: list[TableAsset]
    images: list[ImageAsset]
    preferred_table_ids: tuple[str, ...] = ()


def _outline_titles(items: list[OutlinePage]):
    """Strip only complete, consecutive pagination labels supplied by the model."""
    for title, group in groupby(items, key=lambda item: _PAGINATION.sub("", item.title)):
        entries = list(group)
        label_matches = [_PAGINATION.search(item.title) for item in entries]
        if title and len(entries) > 1 and all(
            match is not None and (match[1] or match[2]) == f"{number}/{len(entries)}"
            for number, match in enumerate(label_matches, 1)
        ):
            yield from ((item, title) for item in entries)
        else:
            yield from ((item, item.title) for item in entries)


def _number_titles(pages: list[_Page]) -> None:
    for title, group in groupby(pages, key=lambda page: page.title):
        related = list(group)
        if len(related) > 1:
            for number, page in enumerate(related, 1):
                page.title = f"{title}（{number}/{len(related)}）"


def _get_refs(ids, index, label):
    unknown = set(ids) - index.keys()
    if unknown:
        raise PlanningError(f"大纲引用了未知{label} {', '.join(sorted(unknown))}")
    return [index[item] for item in dict.fromkeys(ids)]


def _section_pages(sections: list[SourceSection], limit: int) -> list[list[SourceSection]]:
    pages: list[list[SourceSection]] = [[]]
    used = 0
    for section in sections:
        remaining = section.content_markdown
        if not remaining:
            pages[-1].append(section)
        while remaining:
            if used >= limit:
                pages.append([])
                used = 0
            end = _cut(remaining, limit - used)
            if end + used > limit and used:
                pages.append([])
                used = 0
                continue
            fragment, remaining = remaining[:end], remaining[end:]
            if fragment.strip():
                pages[-1].append(section.model_copy(update={"content_markdown": fragment}))
                used += end
    return [page for page in pages if page]


def _selected_assets(section_pages, assets, related_field, id_field):
    assigned = [[] for _ in section_pages]
    for asset in assets:
        candidates = [
            position for position, sections in enumerate(section_pages)
            if any(getattr(asset, id_field) in getattr(section, related_field) for section in sections)
        ]
        available = candidates or range(len(section_pages))
        target = min(available, key=lambda position: len(assigned[position]))
        assigned[target].append(asset)
    return assigned


def _split_page(outline: OutlinePage, page: _Page, context_limit: int) -> list[_Page]:
    size = sum(len(section.content_markdown) for section in page.sections)
    estimate = outline.estimated_chars or size
    capacity = _capacity(page.slide)
    native_tables = [table for table in page.tables if table.table_id in page.preferred_table_ids]
    if native_tables and _fit_layout_tables(page.slide, native_tables):
        # The outline may include native table cell text in its estimate. It need not occupy body slots.
        estimate = max(0, estimate - sum(len(_table_text(table)) for table in native_tables))
    requires_split = capacity > 0 and estimate * 10 > capacity * 13
    if not requires_split and size <= context_limit:
        return [page]
    if size:
        pieces = max(2, (estimate + capacity - 1) // capacity) if requires_split else 1
        fragment_limit = max(1, min(context_limit, (size + pieces - 1) // pieces))
        section_pages = _section_pages(page.sections, fragment_limit)
    else:
        asset_count = len(page.tables) + len(page.images)
        section_pages = [page.sections] + [[] for _ in range(asset_count - 1)]
    if len(section_pages) <= 1:
        return [page]
    tables = _selected_assets(section_pages, page.tables, "related_table_ids", "table_id")
    images = _selected_assets(section_pages, page.images, "related_image_ids", "image_id")
    return [
        _Page(
            page.title, page.slide, page.rationale, sections, table_list, image_list,
            tuple(table.table_id for table in table_list if table.table_id in page.preferred_table_ids),
        )
        for sections, table_list, image_list in zip(section_pages, tables, images)
    ]


def _normalize_text(fill: TextFill) -> TextFill:
    paragraphs = [line.strip() for paragraph in fill.paragraphs for line in paragraph.splitlines() if line.strip()]
    return TextFill(paragraphs=paragraphs)


def _inconsistent_reference_tables(bundle: SourceBundle) -> set[str]:
    """Identify table headers that disagree with the same column's labeled pair of estimates."""
    tables = {table.table_id: table for table in bundle.tables}
    conflicted = set()
    estimate_pair = re.compile(r"\bm(OS|PFS)\s*[:：]\s*(\d+(?:\.\d+)?)\s*(?:m|个月)?\s*vs\.?\s*(\d+(?:\.\d+)?)", re.I)
    for section in bundle.sections:
        for column in re.split(r"(?m)^### +", section.content_markdown)[1:]:
            if not column.startswith(("左栏", "右栏")):
                continue
            pairs = list(estimate_pair.finditer(column))
            if len(pairs) != 1:
                continue
            pair = pairs[0]
            for table_id in re.findall(r"\[表格\s+(\w+)[:：]", column):
                table = tables.get(table_id)
                if table is None:
                    continue
                for index, header in enumerate(table.headers):
                    metric = re.search(r"\bm(OS|PFS)\b", header, re.I)
                    if metric and metric[1].upper() != pair[1].upper():
                        leading = [re.match(r"\s*\d+(?:\.\d+)?", row[index]) for row in table.rows if index < len(row)]
                        if [value[0].strip() for value in leading if value] == [pair[2], pair[3]]:
                            conflicted.add(table_id)
    return conflicted


def _trim_redundant_continuations(pages: list[SlidePagePlan], layouts: list[TemplateSlideSchema]) -> list[SlidePagePlan]:
    by_layout = {layout.template_slide_index: layout for layout in layouts}

    def normalized(text):
        return "".join(character for character in text.casefold() if character.isalnum())

    kept = [pages[0]]
    seen = [normalized(line) for fill in pages[0].slot_fills.values() if isinstance(fill, TextFill)
            for line in fill.paragraphs]
    for page in pages[1:]:
        roles = {slot.slot_id: slot.role for slot in by_layout[page.template_slide_index].slots}
        title_text = " ".join(
            line for key, fill in page.slot_fills.items()
            if isinstance(fill, TextFill) and roles[key] in _TITLE_ROLE
            for line in fill.paragraphs
        )
        body = [normalized(line) for key, fill in page.slot_fills.items()
                if isinstance(fill, TextFill) and roles[key] not in _TITLE_ROLE | {"citation", "glossary"}
                for line in fill.paragraphs if line.strip()]
        figures = any(isinstance(fill, (TableFill, ImageFill)) for fill in page.slot_fills.values())
        raw_body = [
            line.strip() for key, fill in page.slot_fills.items()
            if isinstance(fill, TextFill) and roles[key] not in _TITLE_ROLE | {"citation", "glossary"}
            for line in fill.paragraphs if line.strip()
        ]
        bare_number_only = bool(raw_body) and all(
            re.fullmatch(r"[\d.,%‰+\-–—~～个月年天例组()（）\s]+", item) for item in raw_body
        )
        thin_continuation = (
            re.search(r"[（(]续\d*[)）]", title_text)
            and not figures
            and not any(_han_count(item) >= 12 for item in raw_body)
        )
        if thin_continuation:
            continue
        new = [line for line in body if line and not any(line.removesuffix("研究") in known for known in seen)]
        if figures or (new and not bare_number_only):
            kept.append(page.model_copy(update={"page_number": pages[0].page_number + len(kept)}))
            seen.extend(body)
    return kept


def _discordant_intervals(page: _Page) -> set[str]:
    def intervals(texts):
        result = defaultdict(set)
        for text in texts:
            for match in _HR_INTERVAL.finditer(text):
                result[match["estimate"]].add((match["lower"], match["upper"]))
        return result

    typed = intervals(section.content_markdown for section in page.sections)
    visual = intervals(image.visual_context for image in page.images)
    return {estimate for estimate in typed.keys() & visual.keys() if typed[estimate] != visual[estimate]}


def _fits(fill: TextFill, slot: TemplateSlot) -> bool:
    limit = text_limit(slot)
    return (limit is None or sum(map(len, fill.paragraphs)) <= limit) and (
        slot.max_bullets is None or len(fill.paragraphs) <= slot.max_bullets
    ) and _semantic_length_issue("\n".join(fill.paragraphs), slot) is None


def _han_count(text: str) -> int:
    return len(re.findall(r"[\u3400-\u9fff]", text))


def _semantic_length_issue(text: str, slot: TemplateSlot) -> str | None:
    """Validate physical body space separately from short semantic card labels."""
    compact = re.sub(r"\s+", "", text)
    if not compact:
        return None
    if slot.slot_role == "body_slot":
        minimum = slot.min_body_chars if slot.min_body_chars is not None else 12
        if minimum and _han_count(text) < minimum:
            return f"物理正文至少需要 {minimum} 个汉字"
    if slot.slot_role == "card_label" or slot.role == "card_label":
        if (
            _han_count(text) < 4
            and not _METRIC_ONLY.fullmatch(compact)
            and not re.search(r"[A-Za-z]{2,}\s+\d", text)
        ):
            return "短标签需要完整中文，或使用带单位、百分比的有效指标"
    return None


def _fit_text(fill: TextFill, slot: TemplateSlot, client: ModelClient, *, suffix: str = "") -> TextFill:
    fill = _normalize_text(fill)
    if _fits(fill, slot):
        return fill
    if slot.max_bullets and len(fill.paragraphs) > slot.max_bullets:
        split = slot.max_bullets - 1
        joined = TextFill(paragraphs=[*fill.paragraphs[:split], "；".join(fill.paragraphs[split:])])
        if _fits(joined, slot) and numeric_facts("\n".join(joined.paragraphs)) == numeric_facts("\n".join(fill.paragraphs)):
            return joined
    try:
        result = client.complete(_prompt(REWRITE_PROMPT, {
            "slot_id": slot.slot_id, "role": slot.role, "max_chars": text_limit(slot),
            "max_bullets": slot.max_bullets, "paragraphs": fill.paragraphs,
            "slot_role": slot.slot_role, "min_body_chars": slot.min_body_chars,
            "required_title_suffix": suffix or None,
        }), TextFill)
    except ModelError:
        return fill
    result = _normalize_text(result)
    if not result.paragraphs or not _fits(result, slot) or not result.paragraphs[-1].endswith(suffix):
        return fill
    if numeric_facts("\n".join(result.paragraphs)) != numeric_facts("\n".join(fill.paragraphs)):
        return fill
    return result


def _table_text(table: TableAsset | TableFill) -> str:
    return "\n".join([*table.headers, *(cell for row in table.rows for cell in row)])


def _table_duration_facts(table: TableAsset) -> set[str]:
    # A unit declared next to the endpoint applies to the leading estimate in its data cells.
    month_label = re.compile(r"[，,]\s*(?:月|months?)\s*[(（]", re.I)
    result = set()
    month_columns = {index for index, header in enumerate(table.headers) if month_label.search(header)}
    for row in table.rows:
        if not row:
            continue
        columns = range(1, len(row)) if month_label.search(row[0]) else month_columns
        for column in columns:
            if column < len(row) and (estimate := re.match(r"^\s*(\d+(?:\.\d+)?)\s*[(（\n]", row[column])):
                result.update(numeric_facts(estimate[1] + "月"))
    return result


def _content_facts(sections, tables, images) -> set[str]:
    parts = [f"{section.title}\n{section.content_markdown}" for section in sections]
    parts.extend(f"{table.title}\n{table.summary}\n{_table_text(table)}" for table in tables)
    parts.extend(f"{image.caption}\n{image.vlm_description}" for image in images)
    return numeric_facts("\n".join(parts)).union(*(_table_duration_facts(table) for table in tables))


def _verify_facts(text: str, allowed: set[str], label: str) -> None:
    if facts := numeric_facts(text) - allowed:
        raise PlanningError(f"{label}含未在资料出现的数字、日期或单位：{', '.join(sorted(facts))}")


_GENERIC_TITLES = {"强化学习", "研究结果", "核心内容", "方法", "实验", "结论", "结果"}


def _clean_title(text: str, fallback: str = "") -> str:
    cleaned = re.sub(r"\s+", " ", text).strip(" ，,。.;；")
    fallback = re.sub(r"\s+", " ", fallback).strip(" ，,。.;；")
    chinese = len(re.findall(r"[\u3400-\u9fff]", cleaned))
    english_words = re.findall(r"[A-Za-z]{3,}", cleaned)
    poor = (
        not cleaned
        or cleaned in _GENERIC_TITLES
        or len(cleaned) > 44
        or (chinese < 4 and len(english_words) >= 4)
        or bool(re.search(r"\b(?:shows|jumping|significant increase)\b", cleaned, re.I))
    )
    if poor:
        cleaned = fallback
    return cleaned or "研究结果"


def _safe_outline_title(
    text: str,
    allowed: set[str],
    fallback: str,
    label: str,
    warnings: list[str] | None,
) -> str:
    text = _clean_title(text, fallback)
    try:
        _verify_facts(text, allowed, label)
        return text
    except PlanningError:
        cleaned = _QUANTITY.sub(
            lambda match: (
                match.group()
                if numeric_facts(match.group()) <= allowed
                else ""
            ),
            text,
        )
        cleaned = re.sub(r"\s+", " ", cleaned).strip(" ，,。.;；")
        fallback = re.sub(r"\s+", " ", fallback).strip(" ，,。.;；")
        result = _clean_title(cleaned, fallback)
        if warnings is not None:
            warnings.append(f"{label}含资料未覆盖的数字，已移除该数字后继续生成。")
        return result


def _unverified_notice(facts: set[str]) -> str:
    return f"发现资料中没有的数字、日期或单位（{'、'.join(sorted(facts))}）"


def _sentences(text: str) -> list[str]:
    return [part.strip() for part in _SENTENCE_SPLIT.split(text) if part.strip()]


def _source_excerpts(page: _Page) -> list[str]:
    excerpts = [sentence for section in page.sections for sentence in _sentences(section.content_markdown)]
    for table in page.tables:
        excerpts.extend(_sentences(table.summary))
        for row in table.rows:
            cells = [f"{table.headers[index]}：{value}" if index < len(table.headers) else value for index, value in enumerate(row)]
            if cells:
                excerpts.append(" | ".join(cells))
    for image in page.images:
        excerpts.extend(_sentences(f"{image.caption}\n{image.vlm_description}"))
    excerpts.extend(section.title for section in page.sections if section.title.strip())
    return list(dict.fromkeys(excerpts))


def _expand_short_body(fill: TextFill, slot: TemplateSlot, page: _Page, allowed: set[str]) -> TextFill:
    """Repair labels such as PPO or R1 by attaching grounded source sentences."""
    current = _normalize_text(fill)
    if _semantic_length_issue("\n".join(current.paragraphs), slot) is None:
        return current
    excerpts = [
        excerpt for excerpt in _source_excerpts(page)
        if numeric_facts(excerpt) <= allowed and _han_count(excerpt) > 0
    ]
    for excerpt in excerpts:
        candidates = (
            TextFill(paragraphs=[*current.paragraphs, excerpt]),
            TextFill(paragraphs=[excerpt]),
        )
        for candidate in candidates:
            if _fits(candidate, slot):
                return candidate
    return current


def _grounded_fallback(fill: TextFill, page: _Page, allowed: set[str]) -> TextFill:
    excerpts = [(text, facts) for text in _source_excerpts(page) if (facts := numeric_facts(text)) <= allowed]
    kept: list[str] = []
    recovered = {
        fact for paragraph in fill.paragraphs
        if (facts := numeric_facts(paragraph)) <= allowed for fact in facts
    }
    for paragraph in fill.paragraphs:
        facts = numeric_facts(paragraph)
        if facts <= allowed:
            kept.append(paragraph)
            recovered.update(facts)
            continue
        for sentence in _sentences(paragraph):
            sentence_facts = numeric_facts(sentence)
            if sentence_facts <= allowed:
                kept.append(sentence)
                recovered.update(sentence_facts)
        missing = (facts & allowed) - recovered
        while missing:
            text, source_facts = max(excerpts, key=lambda item: len(item[1] & missing), default=("", set()))
            if not source_facts & missing:
                break
            kept.append(text)
            recovered.update(source_facts)
            missing -= source_facts
    if not kept and excerpts:
        kept.append(excerpts[0][0])
    return TextFill(paragraphs=kept)


def _ground_text(
    fill: TextFill, slot: TemplateSlot, page: _Page, evidence: dict, allowed: set[str], client: ModelClient,
) -> tuple[TextFill, str]:
    suspect = [paragraph for paragraph in fill.paragraphs if numeric_facts(paragraph) - allowed]
    unverified = numeric_facts("\n".join(suspect)) - allowed
    if not unverified:
        return fill, ""

    needed = numeric_facts("\n".join(suspect)) & allowed
    corrected: TextFill | None = None
    try:
        response = client.complete(_prompt(GROUNDING_PROMPT, {
            "slot_id": slot.slot_id, "role": slot.role, "paragraphs": suspect,
            "max_chars": text_limit(slot), "max_bullets": slot.max_bullets,
            "unverified_facts": sorted(unverified), "allowed_facts": sorted(allowed), "evidence": evidence,
        }), TextFill)
        candidate = _normalize_text(response)
        candidate_text = "\n".join(candidate.paragraphs)
        candidate_facts = numeric_facts(candidate_text)
        original_intervals = {match["estimate"] for match in _HR_INTERVAL.finditer("\n".join(suspect))}
        corrected_intervals = {match["estimate"] for match in _HR_INTERVAL.finditer(candidate_text)}
        complete_intervals = (original_intervals & candidate_facts) <= corrected_intervals
        if needed <= candidate_facts <= allowed and complete_intervals:
            corrected = candidate
    except ModelError:
        pass

    notice = _unverified_notice(unverified)
    if corrected is None:
        return _grounded_fallback(fill, page, allowed), f"{notice}。已保留可核对的内容，并省略无法确认的部分。"
    paragraphs: list[str] = []
    inserted = False
    for paragraph in fill.paragraphs:
        if paragraph not in suspect:
            paragraphs.append(paragraph)
        elif not inserted:
            paragraphs.extend(corrected.paragraphs)
            inserted = True
    return TextFill(paragraphs=paragraphs), f"{notice}。已根据本页资料修正或省略相关内容。"


_TABLE_LABEL = re.compile(r"[a-z][a-z\d_-]{1,}|[\u3400-\u9fff]{2,}")


def _table_labels(text: str) -> set[str]:
    without_quantities = _QUANTITY.sub(" ", text.translate(_ASCII_WIDTH))
    return set(_TABLE_LABEL.findall(without_quantities.casefold()))


def _table_projection(fill: TableFill, source: TableAsset) -> tuple[list[int], list[list[str]]] | None:
    """Resolve intact model rows, allowing only reordering of source rows or headers."""
    columns: list[int] = []
    for header in fill.headers:
        index = next((i for i, original in enumerate(source.headers) if original == header and i not in columns), None)
        if index is None:
            return None
        columns.append(index)
    requested = Counter(map(tuple, fill.rows))
    verified = []
    for row in source.rows:
        if columns and len(row) <= max(columns):
            continue
        values = tuple(row[column] for column in columns) if columns else tuple(row)
        if requested[values]:
            verified.append(row)
            requested[values] -= 1
    return (sorted(columns), verified) if not any(requested.values()) else None


def _reference_table_fill(
    source: TableAsset,
    projection: tuple[list[int], list[list[str]]] | None,
    slot: TemplateSlot,
    include_header: bool,
) -> TableFill:
    width = max(map(len, [source.headers, *source.rows]))
    columns, rows = projection if projection is not None else ([], source.rows)
    columns = (columns or list(range(width)))[:slot.max_cols]
    headers = [source.headers[column] for column in columns if column < len(source.headers)] if include_header else []
    row_cap = slot.max_rows - bool(headers) if slot.max_rows is not None else None
    return TableFill(
        headers=headers,
        rows=[[row[column] if column < len(row) else "" for column in columns] for row in rows[:row_cap]],
    )


def _repair_reference_tables(
    fills: dict[str, SlotFill], slots: dict[str, TemplateSlot], sources: list[TableAsset], number: int,
    warnings: list[str] | None, preferred_table_ids: tuple[str, ...] = (),
) -> None:
    empty_slots = [
        slot for slot in slots.values() if slot.slot_type == "table"
        and not (isinstance(fill := fills.get(slot.slot_id), TableFill) and (fill.headers or fill.rows))
    ]
    evidence = [f"{source.title}\n{_table_text(source)}" for source in sources]
    labels = [_table_labels(text) for text in evidence]
    facts = [numeric_facts(text) for text in evidence]
    label_counts = Counter(label for source_labels in labels for label in source_labels)
    fact_counts = Counter(fact for source_facts in facts for fact in source_facts)
    choices: dict[str, tuple[tuple[int, ...], int, TableFill]] = {}
    owners: dict[int, str] = {}
    for slot_id, slot in slots.items():
        fill = fills.get(slot_id)
        if not isinstance(fill, TableFill) or not (fill.rows or fill.headers):
            continue
        proposed = _table_text(fill)
        proposed_labels, proposed_facts = _table_labels(proposed), numeric_facts(proposed)
        scored = []
        for index, source in enumerate(sources):
            projection = _table_projection(fill, source)
            shared_labels, shared_facts = labels[index] & proposed_labels, facts[index] & proposed_facts
            score = (
                int(projection is not None), sum(label_counts[label] == 1 for label in shared_labels),
                sum(fact_counts[fact] == 1 for fact in shared_facts), len(shared_labels), len(shared_facts),
            )
            scored.append((score, index, projection))
        score, index, projection = max(scored, key=lambda item: item[0])
        label_matches = {i for rank, i, _ in scored if rank[1]}
        fact_matches = {i for rank, i, _ in scored if rank[2]}
        conflict = not score[0] and label_matches and fact_matches and not label_matches & fact_matches
        tied = sum(rank == score for rank, _, _ in scored) > 1
        if not any(score) or conflict or tied:
            fills[slot_id] = TableFill()
            if warnings is not None:
                warnings.append(f"第 {number} 页一张表格的来源无法唯一确认，已省略该表格。")
            continue
        source = sources[index]
        if source.table_id in preferred_table_ids and _table_fits(source, slot):
            restored = _reference_table_fill(source, None, slot, bool(source.headers))
        else:
            restored = _reference_table_fill(source, projection, slot, bool(source.headers) and (projection is None or bool(fill.headers)))
        choices[slot_id] = (score, index, restored)
        if index not in owners or score > choices[owners[index]][0]:
            owners[index] = slot_id

    for slot_id, (_, index, restored) in choices.items():
        if owners[index] != slot_id:
            fills[slot_id] = TableFill()
            if warnings is not None:
                warnings.append(f"第 {number} 页同一份资料表已用于另一处，已省略重复表格。")
        elif restored != fills[slot_id]:
            fills[slot_id] = restored
            if warnings is not None:
                warnings.append(f"第 {number} 页一张表格已按原资料恢复表头和行列数据。")

    for index, source in enumerate(sources):
        if index in owners or source.table_id not in preferred_table_ids:
            continue
        width = max(map(len, [source.headers, *source.rows]))
        height = len(source.rows) + bool(source.headers)
        if not width or not height:
            continue
        slot = next((item for item in empty_slots if (
            (item.max_cols is None or item.max_cols >= width)
            and (item.max_rows is None or item.max_rows >= height)
        )), None)
        if slot is not None:
            fills[slot.slot_id] = _reference_table_fill(source, None, slot, bool(source.headers))
            empty_slots.remove(slot)


def _fill_page(
    page: _Page, number: int, client: ModelClient, layouts: list[TemplateSlideSchema], warnings: list[str] | None,
) -> list[SlidePagePlan]:
    slots = {
        slot.slot_id: slot for slot in page.slide.slots
        if slot.writable and slot.slot_role not in _NON_CONTENT_SLOT_ROLES
    }
    evidence = {
        "sections": [section.model_dump() for section in page.sections],
        "tables": [table.model_dump() for table in page.tables],
        "images": [_image_reference(image) for image in page.images],
    }
    evidence_map = compact_evidence_map(extract_page_evidence(page.sections, page.tables))
    payload = {
        "page_number": number, "template_slide_index": page.slide.template_slide_index,
        "title": page.title, "rationale": page.rationale, **evidence,
        **({"evidence_map": evidence_map} if evidence_map else {}),
        "preferred_table_ids": list(page.preferred_table_ids),
        "slots": [slot.model_dump(exclude_none=True, exclude={"sample_text"}) for slot in slots.values()],
        "overlapping_visual_slots": _layout_overlaps(page.slide),
    }
    response = client.complete(_prompt(FILL_PROMPT, payload), SlidePagePlan)
    if response.page_number != number or response.template_slide_index != page.slide.template_slide_index:
        raise PlanningError(f"第 {number} 页模型返回了不匹配的页码或模板页")

    fills = response.slot_fills.copy()
    unknown = fills.keys() - slots.keys()
    for key in sorted(unknown):
        fill = fills.pop(key)
        if not re.fullmatch(rf"s{page.slide.template_slide_index}_\d+", key):
            continue
        matches = [slot for slot in slots.values() if slot.shape_id == int(key.rsplit("_", 1)[1])]
        if len(matches) == 1 and matches[0].slot_type == fill.type and matches[0].slot_id not in fills:
            fills[matches[0].slot_id] = fill
    if unknown and warnings is not None:
        warnings.append(f"第 {number} 页模型返回了不匹配的槽位编号，已按模板核对并继续生成。")
    mismatched = [slot_id for slot_id, fill in fills.items() if fill.type != slots[slot_id].slot_type]
    if mismatched:
        retry_payload = {**payload, "slots": [slots[key].model_dump(exclude_none=True, exclude={"sample_text"})
                                              for key in mismatched]}
        retry_prompt = FILL_PROMPT + "\n这次只修正所列槽位，填充值 type 必须与各槽位的 slot_type 一致。"
        retry = None
        try:
            retry = client.complete(_prompt(retry_prompt, retry_payload), SlidePagePlan)
        except ModelError:
            pass
        valid_retry = retry is not None and retry.page_number == number and retry.template_slide_index == page.slide.template_slide_index
        for slot_id in mismatched:
            fill = retry.slot_fills.get(slot_id) if valid_retry else None
            if fill is not None and fill.type == slots[slot_id].slot_type:
                fills[slot_id] = fill
            else:
                del fills[slot_id]
                if warnings is not None:
                    warnings.append(f"第 {number} 页有一处内容与模板槽位类型不匹配，已留空并继续生成。")
    if page.tables:
        _repair_reference_tables(fills, slots, page.tables, number, warnings, page.preferred_table_ids)
        if len(page.tables) == 1:
            fallback_source = page.tables[0]
            for slot in slots.values():
                if slot.slot_type != "table":
                    continue
                fill = fills.get(slot.slot_id)
                if isinstance(fill, TableFill) and (fill.headers or fill.rows):
                    continue
                if _table_fits(fallback_source, slot):
                    fills[slot.slot_id] = _reference_table_fill(
                        fallback_source,
                        None,
                        slot,
                        bool(fallback_source.headers),
                    )
                    if warnings is not None:
                        warnings.append(
                            f"第 {number} 页模型未保留唯一可核对的资料表，已恢复原表。"
                        )
                    break
    title_slot = next((slot for slot in slots.values() if slot.role in _TITLE_ROLE and slot.slot_type == "text"), None)
    if title_slot is not None:
        existing = fills.get(title_slot.slot_id)
        if existing is not None and not isinstance(existing, TextFill):
            raise PlanningError(f"槽位 {title_slot.slot_id} 的填充值类型错误")
        desired_title = TextFill(paragraphs=[page.title])
        if not _fits(desired_title, title_slot) and isinstance(existing, TextFill):
            shorter = _normalize_text(existing)
            suffix = _PAGINATION.search(page.title)
            if (shorter.paragraphs and _fits(shorter, title_slot)
                and numeric_facts("\n".join(shorter.paragraphs)) == numeric_facts(page.title)
                and (suffix is None or shorter.paragraphs[-1].endswith(suffix.group().strip()))):
                desired_title = shorter
        fills[title_slot.slot_id] = desired_title
    allowed_facts = _content_facts(page.sections, page.tables, page.images)
    image_ids = {image.image_id for image in page.images}
    disputed_estimates = _discordant_intervals(page)
    if disputed_estimates and warnings is not None:
        warnings.append(f"第 {number} 页的原文与附图对风险比置信区间的标注不一致，正文仅保留可核对的点估计。")
    overflow = []
    invalid_images = []
    for slot_id, fill in fills.items():
        slot = slots[slot_id]
        if isinstance(fill, TextFill):
            notice = ""
            pagination = _PAGINATION.search(page.title) if slot is title_slot else None
            if slot is not title_slot:  # Outline-title facts were validated before pagination.
                if disputed_estimates:
                    fill = TextFill(paragraphs=[_HR_INTERVAL.sub(
                        lambda match: f"HR {match['estimate']}" if match["estimate"] in disputed_estimates else match[0],
                        line,
                    ) for line in fill.paragraphs])
                fill, notice = _ground_text(_normalize_text(fill), slot, page, evidence, allowed_facts, client)
                if notice and warnings is not None:
                    warnings.append(f"第 {number} 页{notice}")
            fill = _fit_text(fill, slot, client, suffix=pagination.group().strip() if pagination else "")
            if slot is title_slot and not _fits(fill, slot):
                fill = _compact_title(page.title, slot)
                if warnings is not None:
                    warnings.append(f"第 {number} 页的长标题已压缩以适应模板。")
            if slot is not title_slot:
                if warnings is not None and fill.paragraphs:
                    for mismatch in check_trial_correspondence(
                        fill.paragraphs, page.sections, page.tables, numeric_facts,
                    ):
                        warnings.append(f"第 {number} 页{mismatch}")
            if slot.slot_role == "body_slot":
                fill = _expand_short_body(fill, slot, page, allowed_facts)
            if not _fits(fill, slot):
                if slot.role in ("citation", "glossary"):
                    fills[slot_id] = TextFill()
                    if warnings is not None:
                        warnings.append(f"第 {number} 页脚注空间不足，已省略超长脚注。")
                    continue
                if issue := _semantic_length_issue("\n".join(fill.paragraphs), slot):
                    fills[slot_id] = fill
                    if warnings is not None:
                        warnings.append(f"第 {number} 页槽位 {slot_id} 内容过短：{issue}。已保留可核对资料。")
                    continue
                overflow.append((slot_id, fill))
            fills[slot_id] = fill
            continue
        elif isinstance(fill, TableFill):
            if not page.tables and (unverified := numeric_facts(_table_text(fill)) - allowed_facts):
                verified_rows = [row for row in fill.rows if numeric_facts("\n".join(row)) <= allowed_facts]
                if numeric_facts("\n".join(fill.headers)) <= allowed_facts and verified_rows:
                    fill = TableFill(headers=fill.headers, rows=verified_rows)
                else:
                    fill = TableFill()
                fills[slot_id] = fill
                if warnings is not None:
                    warnings.append(f"第 {number} 页表格{_unverified_notice(unverified)}。已省略无法确认的表格内容。")
            rows = len(fill.rows) + bool(fill.headers)
            cols = max(map(len, [fill.headers, *fill.rows]))
            if (slot.max_rows is not None and rows > slot.max_rows) or (
                slot.max_cols is not None and cols > slot.max_cols
            ):
                headers = fill.headers[: slot.max_cols] if slot.max_cols is not None else fill.headers
                row_cap = (
                    max(0, slot.max_rows - bool(headers))
                    if slot.max_rows is not None
                    else len(fill.rows)
                )
                bounded_rows = [
                    row[: slot.max_cols] if slot.max_cols is not None else row
                    for row in fill.rows[:row_cap]
                ]
                fill = TableFill(headers=headers, rows=bounded_rows)
                fills[slot_id] = fill
                if warnings is not None:
                    warnings.append(
                        f"第 {number} 页表格超过模板容量，已保留前 {len(headers)} 列、"
                        f"{len(bounded_rows)} 行数据。"
                    )
            values = _table_text(fill)
        else:
            if isinstance(fill, ImageFill) and fill.image_id not in image_ids:
                invalid_images.append(slot_id)
                if warnings is not None:
                    warnings.append(f"第 {number} 页有一张选图不属于本页资料，已留空并继续生成。")
            continue
        try:
            _verify_facts(values, allowed_facts, f"槽位 {slot_id} ")
        except PlanningError:
            if isinstance(fill, TextFill):
                fill = _grounded_fallback(fill, page, allowed_facts)
                fills[slot_id] = fill
            elif isinstance(fill, TableFill):
                safe_headers = (
                    fill.headers
                    if numeric_facts("\n".join(fill.headers)) <= allowed_facts
                    else []
                )
                safe_rows = [
                    row for row in fill.rows
                    if numeric_facts("\n".join(row)) <= allowed_facts
                ]
                fill = TableFill(headers=safe_headers, rows=safe_rows)
                fills[slot_id] = fill
            if warnings is not None:
                warnings.append(f"第 {number} 页槽位 {slot_id} 含无法核对的数字，已删除不确定片段并继续。")
    for slot_id, _ in overflow:
        del fills[slot_id]
    for slot_id in invalid_images:
        del fills[slot_id]
    initial = SlidePagePlan(
        page_number=number, template_slide_index=page.slide.template_slide_index,
        rationale=page.rationale, slot_fills=fills,
    )
    if overflow:
        analyzed = any(slot.bounds_emu for slot in slots.values())
        pages = place_text_overflow(initial, page.slide, layouts, overflow, page.title, cut=_cut,
                                    keep_whole_paragraphs=analyzed)
        return _trim_redundant_continuations(pages, layouts) if analyzed else pages
    return [initial]


def _append_closing_page(plan: SlidePlan, schema: TemplateSchema) -> SlidePlan:
    closing = next(
        (slide for slide in reversed(schema.slides) if slide.usable and slide.layout_type == "closing"),
        None,
    )
    pages = [
        page.model_copy(update={"page_number": number})
        for number, page in enumerate(plan.slides, 1)
    ]
    if closing is not None:
        pages.append(SlidePagePlan(
            page_number=len(pages) + 1,
            template_slide_index=closing.template_slide_index,
            rationale="保留模板固定致谢页",
        ))
    return plan.model_copy(update={"slides": pages})


def _cap_plan_pages(plan: SlidePlan, schema: TemplateSchema, maximum: int = 14) -> SlidePlan:
    """Prefer evidence pages and remove low-value text overflow pages before final numbering."""
    if len(plan.slides) <= maximum:
        return plan
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    protected = []
    removable = []
    for index, page in enumerate(plan.slides):
        layout = layouts[page.template_slide_index]
        evidence = any(isinstance(fill, (TableFill, ImageFill)) for fill in page.slot_fills.values())
        title = " ".join(
            line for key, fill in page.slot_fills.items()
            if isinstance(fill, TextFill)
            and any(slot.slot_id == key and slot.role in _TITLE_ROLE for slot in layout.slots)
            for line in fill.paragraphs
        )
        if index == 0 or evidence or layout.layout_type in {"agenda", "closing"}:
            protected.append(index)
        else:
            removable.append((1 if re.search(r"[（(]续\d*[)）]", title) else 0, index))
    keep = set(protected)
    capacity = maximum - len(keep)
    keep.update(index for _, index in sorted(removable)[:max(0, capacity)])
    if len(keep) < maximum:
        keep.update(index for index in range(len(plan.slides)) if index not in keep)
        keep = set(sorted(keep)[:maximum])
    pages = [
        page.model_copy(update={"page_number": number})
        for number, page in enumerate(
            (page for index, page in enumerate(plan.slides) if index in keep),
            1,
        )
    ]
    return plan.model_copy(update={"slides": pages})


def _page_content_summary(
    page: SlidePagePlan,
    layout: TemplateSlideSchema,
) -> tuple[str, int, int, int]:
    slots = {slot.slot_id: slot for slot in layout.slots}
    text_parts = []
    table_cells = 0
    image_count = 0
    substantive_chars = 0
    for slot_id, fill in page.slot_fills.items():
        slot = slots.get(slot_id)
        if slot is None or slot.role == "navigation_item":
            continue
        if isinstance(fill, TextFill):
            text = "\n".join(fill.paragraphs).strip()
            if not text:
                continue
            text_parts.append(text)
            if slot.role not in _TITLE_ROLE and slot.slot_role not in {"badge_or_index", "page_number"}:
                substantive_chars += len(re.sub(r"\s+", "", text))
        elif isinstance(fill, TableFill):
            table_cells += len(fill.headers) + sum(len(row) for row in fill.rows)
            text_parts.extend(fill.headers)
            text_parts.extend(cell for row in fill.rows for cell in row)
        elif isinstance(fill, ImageFill):
            image_count += 1
    return "\n".join(text_parts), substantive_chars, table_cells, image_count


def _substantive_page(page: SlidePagePlan, layout: TemplateSlideSchema) -> bool:
    if layout.layout_type in {"cover", "agenda", "closing"}:
        return True
    if page.page_number == 1 and any(
        isinstance(fill, TextFill) and fill.paragraphs
        for fill in page.slot_fills.values()
    ):
        return True
    _, text_chars, table_cells, image_count = _page_content_summary(page, layout)
    return text_chars >= 12 or table_cells >= 3 or image_count > 0


def _apply_narrative_edits(
    plan: SlidePlan,
    schema: TemplateSchema,
    review: NarrativePlanReview,
    warnings: list[str] | None,
) -> SlidePlan:
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    edits = sorted(review.pages, key=lambda edit: edit.source_page)
    pages = []
    seen = set()
    for edit in edits:
        if (
            edit.source_page < 1
            or edit.source_page > len(plan.slides)
            or edit.source_page in seen
        ):
            continue
        seen.add(edit.source_page)
        page = plan.slides[edit.source_page - 1]
        layout = layouts[page.template_slide_index]
        if not _substantive_page(page, layout):
            continue
        original_text, _, _, _ = _page_content_summary(page, layout)
        allowed_facts = numeric_facts(
            original_text + "\n" + page.rationale + "\n" + page.speaker_notes
        )
        edited_facts = numeric_facts(edit.title + "\n" + edit.takeaway)
        title = _clean_title(edit.title, page.rationale)
        takeaway = edit.takeaway.strip()
        if edited_facts - allowed_facts:
            title = next(
                (
                    "\n".join(fill.paragraphs)
                    for slot_id, fill in page.slot_fills.items()
                    if isinstance(fill, TextFill)
                    and any(
                        slot.slot_id == slot_id and slot.role in _TITLE_ROLE
                        for slot in layout.slots
                    )
                ),
                title,
            )
            takeaway = ""
        fills = dict(page.slot_fills)
        title_slot = next(
            (slot for slot in layout.slots if slot.writable and slot.role in _TITLE_ROLE),
            None,
        )
        if title_slot is not None and title:
            fills[title_slot.slot_id] = _compact_title(title, title_slot)
        if takeaway:
            target = next(
                (
                    slot for slot in layout.slots
                    if slot.writable
                    and slot.slot_type == "text"
                    and slot.slot_id not in fills
                    and slot.role not in {"navigation_item"}
                    and slot.role not in _TITLE_ROLE
                ),
                None,
            )
            if target is not None:
                limit = text_limit(target) or 180
                text = takeaway[:limit].rstrip("，,；; ")
                fills[target.slot_id] = TextFill(paragraphs=[text])
        pages.append(page.model_copy(update={
            "page_number": len(pages) + 1,
            "slot_fills": fills,
            "rationale": takeaway or page.rationale,
        }))
    if len(pages) < 3:
        return plan
    if warnings is not None:
        warnings.append(f"叙事编辑阶段将页面整理为 {len(pages)} 页，并重写了行动标题与页面结论。")
    deck_title = review.deck_title.strip()
    if numeric_facts(deck_title) - numeric_facts(plan.deck_title):
        deck_title = plan.deck_title
    return plan.model_copy(update={"deck_title": deck_title or plan.deck_title, "slides": pages})


def _promote_table_charts(
    plan: SlidePlan,
    schema: TemplateSchema,
    warnings: list[str] | None,
) -> SlidePlan:
    """Turn a bounded set of numeric table pages into chart-with-commentary pages."""
    from .visual_pipeline import chart_spec_from_table

    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    palette = [
        color for name, color in schema.theme_colors.items()
        if name in {"accent1", "accent2", "accent3", "dk2", "lt2"}
    ] or ["#2855A3", "#4F8EF7", "#91B8EE", "#65758B", "#EAF2FF"]
    targets = [
        layout for layout in schema.slides
        if layout.usable
        and layout.layout_type not in {"cover", "agenda", "closing"}
        and any(slot.slot_type == "image" for slot in layout.slots)
        and any(slot.slot_type == "text" and slot.role in _TITLE_ROLE for slot in layout.slots)
    ]
    if not targets:
        return plan
    targets.sort(
        key=lambda layout: (
            layout.visual_archetype != "chart_with_commentary",
            -sum(
                slot.width_in or 0
                for slot in layout.slots
                if slot.slot_type == "image"
            ),
        )
    )

    candidates = []
    for index, page in enumerate(plan.slides):
        layout = layouts[page.template_slide_index]
        table_items = [
            (slot_id, fill)
            for slot_id, fill in page.slot_fills.items()
            if isinstance(fill, TableFill) and fill.headers and fill.rows
        ]
        if not table_items:
            continue
        title = next(
            (
                "\n".join(fill.paragraphs)
                for slot_id, fill in page.slot_fills.items()
                if isinstance(fill, TextFill)
                and any(
                    slot.slot_id == slot_id and slot.role in _TITLE_ROLE
                    for slot in layout.slots
                )
            ),
            page.rationale,
        )
        for _, fill in table_items:
            spec = chart_spec_from_table(
                fill,
                title=title,
                width_in=6.2,
                height_in=3.6,
                palette=palette,
            )
            if spec is not None:
                candidates.append((index, page, table_items[0][1], len(fill.rows) * len(fill.headers)))
                break
    if not candidates:
        return plan
    limit = min(4, len(candidates))
    if len(candidates) > limit:
        positions = sorted({
            round(index * (len(candidates) - 1) / max(1, limit - 1))
            for index in range(limit)
        })
        candidates = [candidates[position] for position in positions]

    replacements = {}
    for index, page, table_fill, _ in candidates:
        source_layout = layouts[page.template_slide_index]
        title_fill = next(
            (
                fill for slot_id, fill in page.slot_fills.items()
                if isinstance(fill, TextFill)
                and any(
                    slot.slot_id == slot_id and slot.role in _TITLE_ROLE
                    for slot in source_layout.slots
                )
            ),
            None,
        )
        body_fill = max(
            (
                fill for slot_id, fill in page.slot_fills.items()
                if isinstance(fill, TextFill)
                and any(
                    slot.slot_id == slot_id and slot.role not in _TITLE_ROLE
                    and slot.role != "navigation_item"
                    for slot in source_layout.slots
                )
            ),
            key=lambda fill: sum(len(part) for part in fill.paragraphs),
            default=None,
        )
        if title_fill is None and not page.rationale:
            continue
        target = targets[len(replacements) % len(targets)]
        target_slots = [slot for slot in target.slots if slot.writable]
        target_title = next(
            (slot for slot in target_slots if slot.role in _TITLE_ROLE),
            None,
        )
        target_body = next(
            (
                slot for slot in target_slots
                if slot.slot_type == "text"
                and slot.role not in _TITLE_ROLE
                and slot.role != "navigation_item"
            ),
            None,
        )
        if target_title is None or target_body is None:
            continue
        fills = {
            target_title.slot_id: title_fill or _compact_title(page.rationale, target_title),
            target_body.slot_id: body_fill or TextFill(
                paragraphs=[page.rationale[: text_limit(target_body) or 120]]
            ),
        }
        replacements[index] = page.model_copy(update={
            "template_slide_index": target.template_slide_index,
            "layout_archetype": target.visual_archetype,
            "visual_route": "sandbox_chart",
            "slot_fills": fills,
            "chart_table": table_fill,
        })

    if not replacements:
        return plan
    pages = [replacements.get(index, page) for index, page in enumerate(plan.slides)]
    if warnings is not None:
        warnings.append(f"已将 {len(replacements)} 个数值表页转为图表加解读版式。")
    return plan.model_copy(update={"slides": pages})


def _ensure_story_boundaries(
    plan: SlidePlan,
    schema: TemplateSchema,
) -> SlidePlan:
    """Keep the deck opening and closing in the roles the template provides."""
    pages = list(plan.slides)
    cover = next(
        (layout for layout in schema.slides if layout.usable and layout.layout_type == "cover"),
        None,
    )
    if cover is None and schema.slides and schema.slides[0].usable:
        cover = schema.slides[0]
    closing = next(
        (layout for layout in reversed(schema.slides) if layout.usable and layout.layout_type == "closing"),
        None,
    )
    if cover is not None and pages and pages[0].template_slide_index != cover.template_slide_index:
        title = TextFill(paragraphs=[plan.deck_title])
        body = TextFill(paragraphs=[pages[0].rationale] if pages[0].rationale else [])
        cover_text_slots = sorted(
            (
                slot for slot in cover.slots
                if slot.writable and slot.slot_type == "text" and slot.role != "navigation_item"
            ),
            key=lambda slot: (
                slot.bounds_emu[2] * slot.bounds_emu[3] if slot.bounds_emu else 0,
                slot.max_chars or 0,
            ),
            reverse=True,
        )
        cover_title = cover_text_slots[0] if cover_text_slots else None
        cover_body = next(
            (slot for slot in cover_text_slots[1:] if slot is not cover_title),
            None,
        )
        fills = {}
        if cover_title is not None:
            fills[cover_title.slot_id] = (
                title if _fits(title, cover_title) else _compact_title(plan.deck_title, cover_title)
            )
        if cover_body is not None and body.paragraphs:
            text = "\n".join(body.paragraphs)
            limit = text_limit(cover_body) or 80
            fills[cover_body.slot_id] = TextFill(paragraphs=[text[:limit]])
        pages.insert(0, SlidePagePlan(
            page_number=1,
            template_slide_index=cover.template_slide_index,
            rationale=plan.deck_title,
            layout_archetype=cover.visual_archetype,
            slot_fills=fills,
        ))
    if closing is not None and (
        not pages
        or pages[-1].template_slide_index != closing.template_slide_index
    ):
        pages.append(SlidePagePlan(
            page_number=len(pages) + 1,
            template_slide_index=closing.template_slide_index,
            rationale="保留模板固定致谢页",
        ))
    pages = [
        page.model_copy(update={"page_number": number})
        for number, page in enumerate(pages, 1)
    ]
    return plan.model_copy(update={"slides": pages})


def _diversify_text_pages(
    plan: SlidePlan,
    schema: TemplateSchema,
    warnings: list[str] | None,
) -> SlidePlan:
    """Avoid repeating the template's dark section-divider page for prose pages."""
    source_layouts = {slide.template_slide_index: slide for slide in schema.slides}
    targets = [
        layout for layout in schema.slides
        if layout.usable
        and layout.layout_type not in {"cover", "agenda", "closing", "one_column"}
        and any(slot.slot_type == "text" and slot.role in _TITLE_ROLE for slot in layout.slots)
        and any(slot.slot_type == "text" and slot.role not in _TITLE_ROLE for slot in layout.slots)
    ]
    if not targets:
        return plan
    targets.sort(key=lambda layout: (
        layout.visual_archetype not in {"two_column", "left_text_right_image", "three_visual_cards"},
        layout.template_slide_index,
    ))
    pages = list(plan.slides)
    changed = 0
    for index, page in enumerate(pages):
        layout = source_layouts[page.template_slide_index]
        if layout.layout_type != "one_column" or page.chart_table is not None:
            continue
        has_visual = any(isinstance(fill, (ImageFill, TableFill)) for fill in page.slot_fills.values())
        if has_visual:
            continue
        title = next(
            (
                fill for slot_id, fill in page.slot_fills.items()
                if isinstance(fill, TextFill)
                and any(
                    slot.slot_id == slot_id and slot.role in _TITLE_ROLE
                    for slot in layout.slots
                )
            ),
            None,
        )
        body = max(
            (
                fill for slot_id, fill in page.slot_fills.items()
                if isinstance(fill, TextFill)
                and any(
                    slot.slot_id == slot_id and slot.role not in _TITLE_ROLE
                    for slot in layout.slots
                )
            ),
            key=lambda fill: sum(len(part) for part in fill.paragraphs),
            default=None,
        )
        if title is None and not page.rationale:
            continue
        target = targets[(index + changed) % len(targets)]
        target_title = next(
            (slot for slot in target.slots if slot.writable and slot.role in _TITLE_ROLE),
            None,
        )
        target_body = next(
            (
                slot for slot in target.slots
                if slot.writable and slot.slot_type == "text" and slot.role not in _TITLE_ROLE
            ),
            None,
        )
        if target_title is None or target_body is None:
            continue
        pages[index] = page.model_copy(update={
            "template_slide_index": target.template_slide_index,
            "layout_archetype": target.visual_archetype,
            "slot_fills": {
                target_title.slot_id: title or _compact_title(page.rationale, target_title),
                target_body.slot_id: body or TextFill(),
            },
        })
        changed += 1
    if changed and warnings is not None:
        warnings.append(f"已将 {changed} 个连续文字页调整为正文版式，减少章节页重复。")
    return plan.model_copy(update={"slides": pages})


def _deterministic_editorial_prune(
    plan: SlidePlan,
    schema: TemplateSchema,
    maximum: int = 12,
) -> SlidePlan:
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    indexed = list(enumerate(plan.slides))
    if len(indexed) <= maximum and all(
        _substantive_page(page, layouts[page.template_slide_index])
        for _, page in indexed
    ):
        return plan
    scored = []
    substantive_indexes = set()
    for index, page in indexed:
        layout = layouts[page.template_slide_index]
        _, chars, cells, images = _page_content_summary(page, layout)
        score = chars + cells * 8 + images * 40
        if layout.layout_type in {"cover", "closing"}:
            score += 10000
        elif layout.layout_type == "agenda":
            score += 500
        substantive = _substantive_page(page, layout)
        if substantive:
            substantive_indexes.add(index)
        else:
            score -= 10000
        scored.append((score, -index, page))
    selection_pool = (
        [item for item in scored if -item[1] in substantive_indexes]
        if len(substantive_indexes) >= 4
        else scored
    )
    keep_indexes = {
        -negative_index
        for _, negative_index, _ in sorted(selection_pool, reverse=True)[:maximum]
    }
    pages = [
        page.model_copy(update={"page_number": number})
        for number, (index, page) in enumerate(
            (item for item in indexed if item[0] in keep_indexes),
            1,
        )
    ]
    return plan.model_copy(update={"slides": pages})


def _editorial_review(
    plan: SlidePlan,
    schema: TemplateSchema,
    client: ModelClient,
    warnings: list[str] | None,
) -> SlidePlan:
    pruned = _deterministic_editorial_prune(plan, schema, maximum=12)
    if len(pruned.slides) <= 4:
        return pruned
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    summaries = []
    for page in pruned.slides:
        layout = layouts[page.template_slide_index]
        text, chars, cells, images = _page_content_summary(page, layout)
        summaries.append({
            "source_page": page.page_number,
            "current_title": next(
                (
                    "\n".join(fill.paragraphs)[:80]
                    for slot_id, fill in page.slot_fills.items()
                    if isinstance(fill, TextFill)
                    and any(
                        slot.slot_id == slot_id and slot.role in _TITLE_ROLE
                        for slot in layout.slots
                    )
                ),
                page.rationale[:80],
            ),
            "layout": layout.visual_archetype,
            "semantic_role": layout.semantic_role,
            "text_excerpt": text[:900],
            "substantive_chars": chars,
            "table_cells": cells,
            "image_count": images,
            "substantive": _substantive_page(page, layout),
            "speaker_notes": page.speaker_notes[:300],
        })
    try:
        review = client.complete(
            _prompt(NARRATIVE_EDIT_PROMPT, {
                "target_page_count": "10-12",
                "deck_title": pruned.deck_title,
                "pages": summaries,
            }),
            NarrativePlanReview,
        )
    except (ModelError, ValueError) as exc:
        if warnings is not None:
            warnings.append(f"叙事编辑阶段不可用，已按内容密度保留最多 12 页：{exc}")
        return _deterministic_editorial_prune(
            _promote_table_charts(
                _diversify_text_pages(
                    _ensure_story_boundaries(pruned, schema),
                    schema,
                    warnings,
                ),
                schema,
                warnings,
            ),
            schema,
            maximum=12,
        )
    edited = _ensure_story_boundaries(
        _apply_narrative_edits(pruned, schema, review, warnings),
        schema,
    )
    edited = _diversify_text_pages(edited, schema, warnings)
    edited = _promote_table_charts(edited, schema, warnings)
    return _deterministic_editorial_prune(edited, schema, maximum=12)


def plan_deck(
    schema: TemplateSchema,
    bundle: SourceBundle,
    *,
    client: ModelClient | None = None,
    max_context_chars: int | None = None,
    warnings: list[str] | None = None,
    progress: Callable[[str, int | None, int | None], None] | None = None,
    editorial_review: bool = False,
) -> SlidePlan:
    """Generate an outline and fill only validated native template slots."""
    client = client or ModelClient()
    limit = max_context_chars if max_context_chars is not None else client.settings.max_context_chars
    if limit < 1:
        raise ValueError("MAX_CONTEXT_CHARS 必须为正数")
    slides = {slide.template_slide_index: slide for slide in _planning_layouts(schema)}
    if not slides:
        raise PlanningError("模板中没有可用样板页")
    if not (bundle.sections or bundle.images or bundle.tables):
        raise PlanningError("资料包中没有可用于生成演示文稿的内容")
    inconsistent = _inconsistent_reference_tables(bundle)
    if inconsistent:
        bundle = bundle.model_copy(update={
            "tables": [table for table in bundle.tables if table.table_id not in inconsistent],
            "sections": [section.model_copy(update={"related_table_ids": [key for key in section.related_table_ids
                          if key not in inconsistent]}) for section in bundle.sections],
        })
        if warnings is not None:
            warnings.append("原资料中有表头的指标名称与同栏正文不一致，相关表已留空，保留可核对的正文和原图。")

    if progress is not None:
        progress("正在整理上传资料", None, None)
    materials = _source_context(bundle, client, limit)
    distiller = DocumentDistiller()
    if distiller.should_distill(bundle):
        distilled = distiller.distill(bundle)
        materials["distilled_document"] = distilled.model_dump(mode="json")
        if warnings is not None:
            warnings.append(
                f"资料较长或来源较多，已启用条件提炼："
                f"{len(distilled.core_sections)} 个核心章节、{len(distilled.key_metrics)} 条逐字指标。"
            )
    if progress is not None:
        progress(f"已整理上传资料，共 {len(bundle.sections)} 段文字", None, None)
        progress("正在生成演示文稿大纲", None, None)
    outline = client.complete(_prompt(OUTLINE_PROMPT, {
        "materials": materials,
        "template_slides": [
            {
                "template_slide_index": slide.template_slide_index, "layout_type": slide.layout_type,
                "semantic_role": slide.semantic_role, "capacity": _capacity(slide),
                "title_limit": next((text_limit(slot) for slot in slide.slots if slot.role in _TITLE_ROLE), None),
                "supported_elements": slide.supported_elements,
                "sample_charts_removed": len(slide.read_only_elements),
                "overlapping_visual_slots": _layout_overlaps(slide),
                "image_slots": sum(slot.slot_type == "image" for slot in slide.slots),
                "image_area_percent": [round(slot.bounds_emu[2] * slot.bounds_emu[3] * 100 /
                                             (schema.slide_width_emu * schema.slide_height_emu))
                                       for slot in slide.slots if slot.slot_type == "image" and slot.bounds_emu],
                "table_sizes": [
                    {"rows": slot.max_rows, "columns": slot.max_cols}
                    for slot in slide.slots if slot.slot_type == "table"
                ],
            }
            for slide in slides.values()
        ],
    }), Outline)

    if warnings is not None:
        coverage = analyze_coverage(bundle, outline, ignored_table_ids=inconsistent)
        warnings.extend(coverage.warnings)

    sections = {section.section_id: section for section in bundle.sections}
    tables = {table.table_id: table for table in bundle.tables}
    images = {image.image_id: image for image in bundle.images}
    source_facts = _content_facts(bundle.sections, bundle.tables, bundle.images)
    deck_title = _safe_outline_title(
        outline.deck_title,
        source_facts,
        "研究汇报",
        "文稿标题",
        warnings,
    )
    pages: list[_Page] = []
    for item, title in _outline_titles(outline.slides):
        slide = slides.get(item.template_slide_index)
        if slide is None:
            raise PlanningError(f"大纲引用了不可用的模板页 {item.template_slide_index}")
        title = _safe_outline_title(
            title,
            source_facts,
            item.rationale,
            "大纲页标题",
            warnings,
        )
        cited_sections = _get_refs(item.section_ids, sections, "章节")
        preferred_table_ids = [key for key in item.table_ids if key not in inconsistent]
        planned_tables = _get_refs(preferred_table_ids, tables, "表格")
        if schema.layout_revision and planned_tables and not _fit_layout_tables(slide, planned_tables):
            alternatives = [candidate for candidate in slides.values() if _fit_layout_tables(candidate, planned_tables)]
            if alternatives:
                slide = max(alternatives, key=lambda candidate: (
                    min(len(item.image_ids), sum(slot.slot_type == "image" for slot in candidate.slots)),
                    any(slot.role in _TITLE_ROLE and _fits(TextFill(paragraphs=[title]), slot) for slot in candidate.slots),
                    sum((slot.bounds_emu[2] * slot.bounds_emu[3]) for slot in candidate.slots
                        if slot.slot_type == "table" and slot.bounds_emu),
                ))
        table_ids, image_ids = preferred_table_ids.copy(), item.image_ids.copy()
        for section in cited_sections:
            table_ids.extend(key for key in section.related_table_ids if key in tables)
            image_ids.extend(key for key in section.related_image_ids if key in images)
        page = _Page(
            title, slide, item.rationale,
            cited_sections,
            _get_refs(table_ids, tables, "表格"),
            _get_refs(image_ids, images, "图片"),
            tuple(preferred_table_ids),
        )
        pages.extend(_split_page(item, page, limit))
    _number_titles(pages)
    layouts = list(slides.values())
    planned = []
    total = len(pages)
    if progress is not None:
        progress(f"已完成大纲，共安排 {total} 个页面", 0, total)
    for index, page in enumerate(pages, 1):
        if progress is not None:
            progress(f"正在编排第 {index}/{total} 个页面", index - 1, total)
        planned.extend(_fill_page(page, len(planned) + 1, client, layouts, warnings))
        if progress is not None:
            progress(f"已编排 {index}/{total} 个页面，生成 {len(planned)} 张幻灯片", index, total)
    result = _separate_visuals(SlidePlan(deck_title=deck_title, slides=planned), layouts, warnings)
    result = _cap_plan_pages(_append_closing_page(result, schema), schema)
    if editorial_review:
        result = _editorial_review(result, schema, client, warnings)
    result = decorate_plan(result, schema, bundle)
    result = direct_slide_layouts(result, schema, bundle, warnings)
    return decorate_plan(result, schema, bundle)
