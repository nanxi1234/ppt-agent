"""Inspect rendered PPTX slides and retain only quality-preserving repairs."""

import json
import logging
from collections.abc import Callable
from dataclasses import dataclass, field
from math import ceil
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Literal

from .config import Settings
from core.qc_reflector import ContactSheetReview, review_contact_sheets, run_code_quality_gate
from .llm_client import ModelClient, ModelError
from .models import (
    ImageFill, QAIssue, QAReport, SlidePagePlan, SlidePlan, SourceBundle,
    TableFill, TemplateSchema, TemplateSlot, TextFill,
)
from .layout_audit import LayoutIssue, audit_pptx_layout
from .planner import numeric_facts
from .pptx_builder import build_pptx
from .prompts.visual_qa import INSPECT_PROMPT, SHORTEN_PROMPT
from .rendering import RenderUnavailable, render_slides

log = logging.getLogger(__name__)
_FONT_NOTICE = "LibreOffice 渲染使用本机字体。请安装模板字体和 Noto Sans CJK（思源黑体），减少中文字宽漂移。"


@dataclass
class QAResult:
    plan: SlidePlan
    reports: list[QAReport] = field(default_factory=list)
    rounds: int = 0
    warnings: list[str] = field(default_factory=list)
    status: Literal["passed", "failed", "skipped"] = "skipped"
    font_reductions: dict[tuple[int, str], float] = field(default_factory=dict)
    removed_images: set[tuple[int, str]] = field(default_factory=set)
    layout_issues: list[LayoutIssue] = field(default_factory=list)
    code_quality: dict | None = None


def _warn(result: QAResult, message: str) -> None:
    result.warnings.append(message)
    log.warning(message)

def _attach_layout_audit(result: QAResult, output: Path, schema: TemplateSchema) -> QAResult:
    try:
        issues = audit_pptx_layout(output, schema)
    except Exception as exc:
        log.warning("确定性版式验收跳过：%s", exc)
        return result
    result.layout_issues = issues
    for issue in issues:
        _warn(result, issue.detail)
    return result


def _attach_code_gate(result: QAResult, output: Path, schema: TemplateSchema) -> QAResult:
    gate = run_code_quality_gate(output, schema, result.plan)
    result.code_quality = gate.model_dump(mode="json")
    for error in gate.errors:
        _warn(result, f"代码硬门禁：{error}")
    return result


def _contact_sheet_reports(
    reviews: list[ContactSheetReview],
    plan: SlidePlan,
    schema: TemplateSchema,
) -> tuple[dict[int, QAReport], list[str]]:
    layouts = {
        slide.template_slide_index: slide
        for slide in schema.slides
    }
    reports: dict[int, QAReport] = {
        index: QAReport(page_number=page.page_number, passed=True, issues=[])
        for index, page in enumerate(plan.slides)
    }
    warnings: list[str] = []
    issue_type_map = {
        "overlap": "element_overlap",
        "text_overflow": "text_overflow",
        "low_contrast": "low_contrast",
        "empty_void": "empty_void",
        "stock_photo_leftover": "stock_photo_leftover",
        "nav_mismatch": "nav_mismatch",
    }
    for review_index, review in enumerate(reviews):
        if not review.overall_pass and not review.defects:
            first_page = review_index * 12
            affected = range(first_page, min(first_page + 12, len(plan.slides)))
            for index in affected:
                reports[index].passed = False
            warnings.append(
                f"Contact Sheet {review_index + 1} 返回未通过，但没有提供可定位的缺陷。"
            )
        for defect in review.defects:
            index = defect.slide_num - 1
            if index not in reports:
                warnings.append(f"Contact Sheet 引用了不存在的页码 P{defect.slide_num:02d}")
                continue
            page = plan.slides[index]
            slots = layouts[page.template_slide_index].slots
            if defect.issue_type == "nav_mismatch":
                candidates = [slot for slot in slots if slot.role == "navigation_item"]
            elif defect.issue_type in {"stock_photo_leftover", "empty_void"}:
                candidates = [slot for slot in slots if slot.slot_type == "image"]
            else:
                candidates = [
                    slot for slot in slots
                    if slot.slot_type == "text" and slot.slot_role in {"body_slot", "title"}
                ]
            if not candidates:
                candidates = [slot for slot in slots if slot.writable]
            slot_id = candidates[0].slot_id if candidates else "page"
            reports[index].issues.append(QAIssue(
                slot_id=slot_id,
                issue_type=issue_type_map[defect.issue_type],
                severity=defect.severity,
                suggestion=f"{defect.repair_action}：{defect.description}",
            ))
    for report in reports.values():
        if report.issues:
            report.passed = False
    return reports, warnings


def _inspect(client, image: bytes, page: SlidePagePlan, slots: dict[str, TemplateSlot]) -> QAReport:
    payload = {
        "page_number": page.page_number,
        "rationale": page.rationale,
        "slots": [
            {
                **slot.model_dump(mode="json", exclude_none=True),
                "fill": page.slot_fills[slot.slot_id].model_dump(mode="json") if slot.slot_id in page.slot_fills else None,
            }
            for slot in slots.values()
        ],
    }
    prompt = f"{INSPECT_PROMPT}\n\n{json.dumps(payload, ensure_ascii=False)}"
    report = client.complete(prompt, QAReport, kind="vlm", image=image)
    if report.page_number != page.page_number:
        raise ValueError(f"质检模型返回了不匹配的页码 {report.page_number}")
    unknown = {issue.slot_id for issue in report.issues} - slots.keys()
    if unknown:
        raise ValueError(f"质检模型返回了未知槽位 {', '.join(sorted(unknown))}")
    if report.passed == bool(report.issues):
        raise ValueError("质检模型返回的通过状态与问题清单矛盾")
    return report


def _shorten(client, fill: TextFill, slot: TemplateSlot, suggestion: str) -> TextFill | None:
    original = "\n".join(fill.paragraphs)
    original_length = sum(len(paragraph) for paragraph in fill.paragraphs)
    if original_length <= 1:
        return None
    target = min(ceil(original_length * 0.8), original_length - 1)
    if slot.max_chars is not None:
        target = min(target, int(slot.max_chars * 1.15))
    payload = {
        "slot": slot.model_dump(mode="json", exclude_none=True),
        "max_revised_chars": target,
        "original_fill": fill.model_dump(mode="json"),
        "qa_suggestion": suggestion,
    }
    prompt = f"{SHORTEN_PROMPT}\n\n{json.dumps(payload, ensure_ascii=False)}"
    revised = client.complete(prompt, TextFill)
    paragraphs = [line.strip() for paragraph in revised.paragraphs for line in paragraph.splitlines() if line.strip()]
    length = sum(len(paragraph) for paragraph in paragraphs)
    if not paragraphs or length > target or length < round(original_length * 0.7):
        return None
    if slot.max_bullets is not None and len(paragraphs) > slot.max_bullets:
        return None
    if numeric_facts("\n".join(paragraphs)) != numeric_facts(original):
        return None
    return TextFill(paragraphs=paragraphs)


def _source_includes(text: str, bundle: SourceBundle) -> bool:
    return any(text in section.content_markdown for section in bundle.sections)


def _clear_placeholder(fill, slot: TemplateSlot, bundle: SourceBundle):
    # Reject image false positives that would discard a selected source asset.
    if slot.slot_type == "image":
        return fill
    if isinstance(fill, TextFill):
        sample = slot.sample_text.strip()
        actual = "\n".join(fill.paragraphs).strip()
        if sample and actual == sample and not _source_includes(sample, bundle):
            return TextFill()
    elif isinstance(fill, TableFill):
        sample = slot.sample_text.strip()
        rows = ([fill.headers] if fill.headers else []) + fill.rows
        actual = "\n".join("\t".join(row) for row in rows).strip()
        if sample and actual == sample and not _source_includes(sample, bundle):
            return TableFill()
    return fill


def _repair_page(
    client, report: QAReport, page: SlidePagePlan, slots: dict[str, TemplateSlot],
    bundle: SourceBundle, round_number: int, result: QAResult,
    fonts: dict[tuple[int, str], float], removed_images: set[tuple[int, str]],
) -> bool:
    changed = False
    handled: set[str] = set()
    issues = sorted(report.issues, key=lambda issue: issue.issue_type != "placeholder_leak")
    for issue in issues:
        slot_id = issue.slot_id
        if slot_id in handled:
            continue
        slot = slots[slot_id]
        fill = page.slot_fills.get(slot_id)
        key = (page.page_number, slot_id)
        if issue.issue_type == "placeholder_leak" and round_number == 1:
            if slot.slot_type == "image" and not isinstance(fill, ImageFill):
                removed_images.add(key)
                changed = True
                handled.add(slot_id)
            else:
                revised = _clear_placeholder(fill, slot, bundle)
                if revised is not None and revised != fill:
                    page.slot_fills[slot_id] = revised
                    changed = True
                    handled.add(slot_id)
        elif issue.issue_type == "text_overflow" and isinstance(fill, TextFill) and any(fill.paragraphs):
            handled.add(slot_id)
            if round_number == 1:
                try:
                    revised = _shorten(client, fill, slot, issue.suggestion)
                except (ModelError, ValueError) as exc:
                    _warn(result, f"第 {page.page_number} 页槽位 {slot_id} 精简失败：{exc}")
                    continue
                if revised is None:
                    _warn(result, f"第 {page.page_number} 页槽位 {slot_id} 的精简未达到长度、段落或数据保留要求")
                    continue
                page.slot_fills[slot_id] = revised
            else:
                fonts[key] = fonts.get(key, 0) + 1.5
            changed = True
    return changed


def _score(report: QAReport) -> tuple[int, int, int]:
    return tuple(sum(issue.severity == severity for issue in report.issues) for severity in ("high", "medium", "low"))


def _prefer(candidate: QAReport, previous: QAReport) -> bool:
    candidate_score, previous_score = _score(candidate), _score(previous)
    if candidate_score != previous_score:
        return candidate_score < previous_score
    old_issues = {(issue.slot_id, issue.issue_type, issue.severity) for issue in previous.issues}
    new_issues = {(issue.slot_id, issue.issue_type, issue.severity) for issue in candidate.issues}
    return new_issues <= old_issues


def _screenshots(path: Path, pages: int) -> list[bytes]:
    screenshots = render_slides(path)
    if len(screenshots) != pages:
        raise RenderUnavailable(f"渲染页数不匹配（预期 {pages} 页，得到 {len(screenshots)} 页）")
    return screenshots


def run_visual_qa(
    template_path: Path,
    schema: TemplateSchema,
    bundle: SourceBundle,
    plan: SlidePlan,
    output_path: Path,
    *,
    client: ModelClient | None = None,
    max_qa_rounds: int | None = None,
    skip: bool = False,
    progress: Callable[[str, int | None, int | None], None] | None = None,
) -> QAResult:
    """Publish a deck and report completed inspections and repair operations."""
    def notify(message: str, completed: int | None = None, total: int | None = None) -> None:
        if progress is not None:
            progress(message, completed, total)

    result = QAResult(plan=plan.model_copy(deep=True))
    output = build_pptx(template_path, schema, bundle, result.plan, output_path)
    _attach_code_gate(result, output, schema)
    if skip:
        if result.code_quality and not result.code_quality["passed"]:
            result.status = "failed"
        return _attach_layout_audit(result, output, schema)
    client = client or ModelClient()
    if not client.available("vlm"):
        _warn(result, "视觉质检已跳过：未配置可用的 VLM")
        if result.code_quality and not result.code_quality["passed"]:
            result.status = "failed"
        return _attach_layout_audit(result, output, schema)
    if max_qa_rounds is None:
        settings = getattr(client, "settings", None) or Settings.from_env()
        max_qa_rounds = settings.default_max_qa_rounds
    if max_qa_rounds < 0:
        raise ValueError("max_qa_rounds 必须大于或等于 0")

    log.info(_FONT_NOTICE)
    page_count = len(plan.slides)
    try:
        images = _screenshots(output, page_count)
    except RenderUnavailable as exc:
        _warn(result, f"视觉质检已跳过：{exc}")
        if result.code_quality and not result.code_quality["passed"]:
            result.status = "failed"
        return _attach_layout_audit(result, output, schema)

    slots_by_template = {
        slide.template_slide_index: {slot.slot_id: slot for slot in slide.slots}
        for slide in schema.slides
    }
    reports: dict[int, QAReport] = {}
    if hasattr(client, "settings"):
        try:
            reviews = review_contact_sheets(client, images)
        except (ModelError, ValueError) as exc:
            _warn(result, f"Contact Sheet 视觉复核不可用，改用逐页检查：{exc}")
        else:
            reports, contact_warnings = _contact_sheet_reports(reviews, result.plan, schema)
            result.warnings.extend(contact_warnings)
    notify("幻灯片已渲染，开始视觉检查", 0, page_count)
    if not reports:
        for index, page in enumerate(result.plan.slides):
            try:
                reports[index] = _inspect(client, images[index], page, slots_by_template[page.template_slide_index])
            except (ModelError, ValueError) as exc:
                _warn(result, f"第 {page.page_number} 页的视觉质检结果不可用：{exc}")
            notify(f"已处理第 {page.page_number} 页的视觉检查", index + 1, page_count)

    if not reports:
        return result

    altered = False
    with TemporaryDirectory(prefix="ppt-agent-qa-", dir=output.parent) as directory:
        candidate_path = Path(directory) / "candidate.pptx"
        for round_number in range(1, max_qa_rounds + 1):
            failed = [index for index, report in reports.items() if not report.passed]
            if not failed:
                break
            candidate_plan = result.plan.model_copy(deep=True)
            fonts = result.font_reductions.copy()
            removed_images = result.removed_images.copy()
            changed = []
            notify(f"开始第 {round_number} 轮定向修复", 0, len(failed))
            for completed, index in enumerate(failed, 1):
                page = candidate_plan.slides[index]
                slots = slots_by_template[page.template_slide_index]
                if _repair_page(client, reports[index], page, slots, bundle, round_number, result, fonts, removed_images):
                    changed.append(index)
                notify(f"第 {round_number} 轮已处理第 {page.page_number} 页", completed, len(failed))
            if not changed:
                if round_number == 1 and any(
                    issue.issue_type == "text_overflow" for index in failed for issue in reports[index].issues
                ):
                    continue
                break

            result.rounds = round_number
            notify(f"正在生成并渲染第 {round_number} 轮候选稿")
            try:
                build_pptx(
                    template_path, schema, bundle, candidate_plan, candidate_path,
                    font_reductions=fonts, removed_images=removed_images,
                )
                renders = _screenshots(candidate_path, page_count)
            except (RenderUnavailable, OSError, ValueError) as exc:
                _warn(result, f"第 {round_number} 轮质检候选稿无法验证，已保留当前最佳版本：{exc}")
                break

            accepted = False
            notify(f"第 {round_number} 轮候选稿已渲染，开始复检", 0, len(changed))
            for completed, index in enumerate(changed, 1):
                page = candidate_plan.slides[index]
                slots = slots_by_template[page.template_slide_index]
                try:
                    report = _inspect(client, renders[index], page, slots)
                except (ModelError, ValueError) as exc:
                    _warn(result, f"第 {page.page_number} 页的候选稿质检结果不可用：{exc}")
                else:
                    if _prefer(report, reports[index]):
                        reports[index] = report
                        result.plan.slides[index] = page
                        result.font_reductions.update({key: value for key, value in fonts.items() if key[0] == page.page_number})
                        result.removed_images.update(key for key in removed_images if key[0] == page.page_number)
                        accepted = True
                        altered = True
                notify(f"第 {round_number} 轮已处理第 {page.page_number} 页的复检", completed, len(changed))
            if round_number >= 2 and not accepted:
                break

    if altered:
        notify("正在保存质检后保留的版本")
        build_pptx(
            template_path, schema, bundle, result.plan, output,
            font_reductions=result.font_reductions, removed_images=result.removed_images,
        )
    result.reports = [reports[index] for index in sorted(reports)]
    passed_all = len(result.reports) == page_count and all(report.passed for report in result.reports)
    result.status = "passed" if passed_all else "failed"
    for report in result.reports:
        if not report.passed:
            issues = "、".join(f"{issue.slot_id}/{issue.issue_type}" for issue in report.issues)
            _warn(result, f"第 {report.page_number} 页质检未通过，已保留最佳版本。待处理：{issues}")
    _attach_code_gate(result, output, schema)
    if result.code_quality and not result.code_quality["passed"]:
        result.status = "failed"
    return _attach_layout_audit(result, output, schema)
