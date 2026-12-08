"""Structured evidence tracing, outline coverage checks, and multi-trial correspondence verification."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import asdict, dataclass, field
import re
from typing import Callable

from .models import Outline, SourceBundle, SourceSection, TableAsset

_STUDY_NAME = re.compile(
    r"\b(?:SPOTLIGHT|GLOW|ToGA|KEYNOTE-\d+|CheckMate-?\d+|DESTINY-[A-Za-z0-9]+|"
    r"ATTRACTION-\d+|ORIENT-\d+|RATIONALE-\d+|COMPASSION-\d+|MOONLIGHT|"
    r"ILUSTRO|FAST|MONO|REAL-WORLD)\b"
    r"|真实世界研究|事后亚组|汇总分析|合并安全性",
    re.IGNORECASE,
)
_ENDPOINT = re.compile(
    r"\b(?:mOS|mPFS|OS|PFS|ORR|DCR|DOR|HR|pCR|CR|PR|SD|PD|TEAE|TRAE|SAE|AE)\b"
    r"|\d+\s*个月\s*(?:OS|PFS)率?"
    r"|中位总生存期?|中位无进展生存期?|客观缓解率|疾病控制率|总生存|无进展生存|安全性",
    re.IGNORECASE,
)
_SAFETY_GRADE = re.compile(
    r"(?:≥|>=|大于等于)?\s*[1-5](?:\s*[-–—~至]\s*[1-5])?\s*级"
    r"|\bGrade\s*(?:≥|>=)?\s*[1-5](?:\s*[-–—]\s*[1-5])?\b"
    r"|任何级别|任意级别|全部级别|严重不良事件",
    re.IGNORECASE,
)
_HR_CI = re.compile(
    r"\bHR\s*[=:：]?\s*(?P<estimate>\d+(?:\.\d+)?)\s*[(（]\s*(?:9[05]\s*%\s*CI\s*[:：]?\s*)?"
    r"(?P<lower>\d+(?:\.\d+)?)\s*[,，–—\-]\s*(?P<upper>\d+(?:\.\d+)?)\s*[)）]",
    re.IGNORECASE,
)
_ENDPOINT_PAIR = re.compile(
    r"\bm?(OS|PFS)\s*[:：为]?\s*(\d+(?:\.\d+)?)\s*(?:m|个月|months?)?\s*(?:vs\.?|对|比)\s*(\d+(?:\.\d+)?)",
    re.IGNORECASE,
)
_SENTENCE_BREAK = re.compile(r"(?<=[。！？；!?;])|\n+")
_NUMBER_TOKEN = re.compile(r"\d+(?:\.\d+)?\s*(?:%|‰|个月|月|例|mg/kg|mg|months?|years?)?", re.IGNORECASE)


@dataclass(frozen=True)
class EvidenceEntry:
    source_id: str
    section_id: str = ""
    source_page: str = ""
    lane: str = "全页"
    study: str = ""
    arm: str = ""
    endpoint: str = ""
    safety_grade: str = ""
    value: str = ""
    table_id: str = ""
    cell_ref: str = ""


@dataclass(frozen=True)
class CoverageReport:
    total_sections: int
    covered_sections: int
    unused_section_ids: list[str] = field(default_factory=list)
    total_key_tables: int = 0
    covered_key_tables: int = 0
    unused_tables: list[dict[str, str]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


def _normalize_study(name: str) -> str:
    cleaned = name.strip()
    return cleaned.upper() if cleaned.isascii() else cleaned


def _detect_studies(text: str) -> list[str]:
    found = []
    for match in _STUDY_NAME.finditer(text):
        token = _normalize_study(match.group(0))
        if token not in found:
            found.append(token)
    return found


def _parse_location(title: str) -> tuple[str, str]:
    parts = [part.strip() for part in title.split("·") if part.strip()]
    lane = "全页"
    page_parts = []
    for part in parts:
        if part in ("左栏", "右栏"):
            lane = part
        else:
            page_parts.append(part)
    source_page = " · ".join(page_parts[:2]) if page_parts else title
    return source_page, lane


def _split_lanes(markdown: str) -> list[tuple[str, str]]:
    chunks = re.split(r"(?m)^###\s+", markdown)
    if len(chunks) == 1:
        return [("全页", markdown)]
    result: list[tuple[str, str]] = []
    if chunks[0].strip():
        result.append(("全页", chunks[0].strip()))
    for chunk in chunks[1:]:
        lines = chunk.splitlines()
        heading = lines[0].strip() if lines else ""
        body = "\n".join(lines[1:]).strip()
        lane = heading if heading in ("左栏", "右栏", "全页注释", "演讲者备注") else "全页"
        if body:
            result.append((lane, body))
    return result


def extract_page_evidence(sections: list[SourceSection], tables: list[TableAsset]) -> list[EvidenceEntry]:
    """Extract cell-level and lane-level evidence records for studies, endpoints, and safety grades."""
    entries: list[EvidenceEntry] = []
    for section in sections:
        source_page, default_lane = _parse_location(section.title)
        section_studies = _detect_studies(section.title)
        for lane, body in _split_lanes(section.content_markdown):
            effective_lane = lane if lane != "全页" else default_lane
            lane_studies = _detect_studies(body) or section_studies
            default_study = lane_studies[0] if len(lane_studies) == 1 else ""
            for sentence in _SENTENCE_BREAK.split(body):
                text = sentence.strip()
                if not text or not _NUMBER_TOKEN.search(text):
                    continue
                studies = _detect_studies(text)
                study = studies[0] if len(studies) == 1 else default_study
                endpoints = [m.group(0) for m in _ENDPOINT.finditer(text)]
                grades = [m.group(0) for m in _SAFETY_GRADE.finditer(text)]
                if not (endpoints or grades or study):
                    continue
                hr_match = _HR_CI.search(text)
                value = hr_match.group(0) if hr_match else " / ".join(
                    m.group(0).strip() for m in _NUMBER_TOKEN.finditer(text)
                )[:80]
                entries.append(EvidenceEntry(
                    source_id=section.source_id,
                    section_id=section.section_id,
                    source_page=source_page,
                    lane=effective_lane,
                    study=study,
                    endpoint=endpoints[0] if endpoints else "",
                    safety_grade=grades[0] if grades else "",
                    value=value,
                ))

    for table in tables:
        source_page, lane = _parse_location(table.title)
        table_studies = _detect_studies(f"{table.title}\n{table.summary}")
        default_study = table_studies[0] if len(table_studies) == 1 else ""
        for r_idx, row in enumerate(table.rows, start=1):
            if not row:
                continue
            row_label = row[0].strip()
            row_studies = _detect_studies(row_label)
            row_study = row_studies[0] if row_studies else default_study
            row_grade_match = _SAFETY_GRADE.search(row_label)
            row_ep_match = _ENDPOINT.search(row_label)
            for c_idx, cell in enumerate(row):
                val = cell.strip()
                if not val or (c_idx == 0 and not _NUMBER_TOKEN.search(val)):
                    continue
                if not _NUMBER_TOKEN.search(val):
                    continue
                header = table.headers[c_idx].strip() if c_idx < len(table.headers) else ""
                col_ep_match = _ENDPOINT.search(header)
                col_grade_match = _SAFETY_GRADE.search(header)
                study = (_detect_studies(header) or [row_study])[0] if (_detect_studies(header) or row_study) else ""
                endpoint = (col_ep_match.group(0) if col_ep_match else "") or (row_ep_match.group(0) if row_ep_match else "")
                safety_grade = (col_grade_match.group(0) if col_grade_match else "") or (row_grade_match.group(0) if row_grade_match else "")
                arm = header if (c_idx > 0 and header and not col_ep_match) else row_label
                cell_ref = f"R{r_idx}C{c_idx + 1}" + (f" ({header})" if header else "")
                entries.append(EvidenceEntry(
                    source_id=table.source_id,
                    source_page=source_page,
                    lane=lane,
                    study=study,
                    arm=arm,
                    endpoint=endpoint,
                    safety_grade=safety_grade,
                    value=val,
                    table_id=table.table_id,
                    cell_ref=cell_ref,
                ))
    return entries


def extract_evidence_index(bundle: SourceBundle) -> list[EvidenceEntry]:
    """Build a full structured evidence index for a source bundle."""
    return extract_page_evidence(bundle.sections, bundle.tables)


def compact_evidence_map(entries: list[EvidenceEntry], limit: int = 40) -> list[dict[str, str]]:
    """Serialize compact evidence anchors for LLM prompt payloads."""
    result = []
    for entry in entries[:limit]:
        item = {
            "page": entry.source_page,
            "lane": entry.lane,
            "study": entry.study,
            "arm": entry.arm,
            "endpoint": entry.endpoint,
            "safety_grade": entry.safety_grade,
            "value": entry.value,
            "table_id": entry.table_id,
            "cell_ref": entry.cell_ref,
        }
        result.append({k: v for k, v in item.items() if v})
    return result


def analyze_coverage(
    bundle: SourceBundle,
    outline: Outline,
    *,
    ignored_table_ids: set[str] = frozenset(),
) -> CoverageReport:
    """Compare outline citations against source sections and key tables."""
    cited_sections: set[str] = set()
    cited_tables: set[str] = set()
    sections_by_id = {section.section_id: section for section in bundle.sections}

    for slide in outline.slides:
        cited_sections.update(slide.section_ids)
        cited_tables.update(slide.table_ids)
        for sec_id in slide.section_ids:
            section = sections_by_id.get(sec_id)
            if section is not None:
                cited_tables.update(section.related_table_ids)

    key_tables = [
        table for table in bundle.tables
        if table.table_id not in ignored_table_ids and bool(table.rows)
    ]
    unused_tables = [
        {"table_id": table.table_id, "title": table.title}
        for table in key_tables
        if table.table_id not in cited_tables
    ]
    unused_sections = [
        section.section_id for section in bundle.sections
        if section.section_id not in cited_sections
    ]
    warnings = [
        f"大纲未纳入关键资料表 {item['table_id']}（{item['title']}），建议核对素材覆盖率。"
        for item in unused_tables
    ]
    return CoverageReport(
        total_sections=len(bundle.sections),
        covered_sections=len(bundle.sections) - len(unused_sections),
        unused_section_ids=unused_sections,
        total_key_tables=len(key_tables),
        covered_key_tables=len(key_tables) - len(unused_tables),
        unused_tables=unused_tables,
        warnings=warnings,
    )


def _norm_num(value: str) -> str:
    return value.strip().rstrip("0").rstrip(".") if "." in value else value.strip()


def _fact_number(value: str) -> str:
    """Compare the numeric token even when one source omits the unit echoed elsewhere."""
    match = re.search(r"\d+(?:\.\d+)?", value)
    return _norm_num(match.group(0)) if match else value


def check_trial_correspondence(
    paragraphs: list[str],
    sections: list[SourceSection],
    tables: list[TableAsset],
    numeric_facts_fn: Callable[[str], set[str]],
) -> list[str]:
    """Verify study-arm, endpoint-label, and HR/CI pairing when a page covers multiple trials or lanes."""
    study_facts: dict[str, set[str]] = defaultdict(set)
    source_hr_tuples: set[tuple[str, str, str]] = set()
    pair_endpoints: dict[tuple[str, str], set[str]] = defaultdict(set)

    def _index_text(text: str, default_study: str = "") -> None:
        studies = _detect_studies(text)
        active_study = studies[0] if len(studies) == 1 else default_study
        if active_study:
            study_facts[active_study].update(numeric_facts_fn(text))
        for match in _HR_CI.finditer(text):
            source_hr_tuples.add((
                _norm_num(match["estimate"]),
                _norm_num(match["lower"]),
                _norm_num(match["upper"]),
            ))
        for match in _ENDPOINT_PAIR.finditer(text):
            ep = match.group(1).upper()
            pair = (_norm_num(match.group(2)), _norm_num(match.group(3)))
            pair_endpoints[pair].add(ep)

    for section in sections:
        sec_studies = _detect_studies(section.title)
        sec_default = sec_studies[0] if len(sec_studies) == 1 else ""
        for _, body in _split_lanes(section.content_markdown):
            lane_studies = _detect_studies(body)
            lane_default = lane_studies[0] if len(lane_studies) == 1 else sec_default
            _index_text(body, lane_default)

    for table in tables:
        table_text = "\n".join([table.title, table.summary, *table.headers, *(c for row in table.rows for c in row)])
        t_studies = _detect_studies(table.title)
        _index_text(table_text, t_studies[0] if len(t_studies) == 1 else "")

    # Identify numeric facts uniquely belonging to a single study on this page
    unique_to_study: dict[str, str] = {}
    if len(study_facts) >= 2:
        fact_owners: dict[str, set[str]] = defaultdict(set)
        for study, facts in study_facts.items():
            for fact in facts:
                fact_owners[_fact_number(fact)].add(study)
        for raw_fact, owners in fact_owners.items():
            if len(owners) == 1:
                unique_to_study[raw_fact] = next(iter(owners))

    mismatches: list[str] = []
    seen_warnings: set[str] = set()
    for paragraph in paragraphs:
        for sentence in _SENTENCE_BREAK.split(paragraph):
            text = sentence.strip()
            if not text:
                continue
            # 1. Cross-study numeric bleed check
            if unique_to_study:
                mentioned = set(_detect_studies(text))
                if len(mentioned) == 1:
                    target_study = next(iter(mentioned))
                    sent_facts = numeric_facts_fn(text)
                    for fact in sorted(sent_facts):
                        owner = unique_to_study.get(_fact_number(fact))
                        if owner and owner != target_study:
                            msg = f"研究 {target_study} 的表述中引用了仅属于 {owner} 的数值（{fact}），请核对组别与数值对应关系。"
                            if msg not in seen_warnings:
                                seen_warnings.add(msg)
                                mismatches.append(msg)

            # 2. Endpoint pair swap check (mOS vs mPFS)
            for match in _ENDPOINT_PAIR.finditer(text):
                ep = match.group(1).upper()
                pair = (_norm_num(match.group(2)), _norm_num(match.group(3)))
                expected_eps = pair_endpoints.get(pair)
                if expected_eps and ep not in expected_eps:
                    expected_str = "/".join(sorted(expected_eps))
                    msg = f"数值对 {pair[0]} vs {pair[1]} 标注为 {ep}，但原资料中对应 {expected_str}，请核对终点标签。"
                    if msg not in seen_warnings:
                        seen_warnings.add(msg)
                        mismatches.append(msg)

            # 3. HR + CI tuple integrity check
            if source_hr_tuples:
                for match in _HR_CI.finditer(text):
                    candidate = (
                        _norm_num(match["estimate"]),
                        _norm_num(match["lower"]),
                        _norm_num(match["upper"]),
                    )
                    if candidate not in source_hr_tuples:
                        msg = (
                            f"风险比及置信区间 HR {candidate[0]} ({candidate[1]}, {candidate[2]}) "
                            "与原资料中的成对区间不匹配，请核对区间归属。"
                        )
                        if msg not in seen_warnings:
                            seen_warnings.add(msg)
                            mismatches.append(msg)

    return mismatches
