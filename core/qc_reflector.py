"""Deterministic deck gates and VLM contact-sheet reflection."""

from __future__ import annotations

import json
import math
import re
from collections.abc import Callable
from dataclasses import dataclass, field
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from typing import Literal

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pydantic import BaseModel, ConfigDict, Field

from src.models import RepairAction, SlidePlan, TemplateSchema, TemplateSlideSchema
from src.pptx_geometry import walk_slide_shapes

MAX_HEAL_ROUNDS = 2
_RESIDUAL = re.compile(
    r"撰写毕业论文五个步骤|这里是小标题|请输入您的|表头1|类别1|"
    r"答辩人\s*[:：]\s*XXX|HasonPPT|二维码|视频教程|关注我的",
    re.I,
)
_ELLIPSIS = re.compile(r"(?:\.\.\.|…)\s*$")


class VisualDefect(BaseModel):
    model_config = ConfigDict(extra="forbid")

    slide_num: int = Field(ge=1)
    severity: Literal["high", "medium"]
    issue_type: Literal[
        "text_overflow", "overlap", "low_contrast", "empty_void",
        "stock_photo_leftover", "nav_mismatch",
    ]
    description: str
    repair_action: RepairAction


class ContactSheetReview(BaseModel):
    model_config = ConfigDict(extra="forbid")

    overall_pass: bool
    defects: list[VisualDefect] = Field(default_factory=list)


class CodeQualityResult(BaseModel):
    passed: bool
    errors: list[str] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    reloaded_slides: int = 0
    leftover_hits: int = 0
    truncated_titles: int = 0
    unreplaced_stock_photos: int = 0
    nav_highlight_mismatches: int = 0
    fragment_blocks: int = 0
    notes_populated_ratio: float = 0


@dataclass
class ReflectionResult:
    rounds: int = 0
    reviews: list[ContactSheetReview] = field(default_factory=list)
    latest_reviews: list[ContactSheetReview] = field(default_factory=list)
    code_quality: CodeQualityResult | None = None
    warnings: list[str] = field(default_factory=list)

    @property
    def passed(self) -> bool:
        return bool(
            self.code_quality
            and self.code_quality.passed
            and all(review.overall_pass for review in self.latest_reviews)
        )


def _font(size: int):
    candidates = [
        Path(r"C:\Windows\Fonts\msyh.ttc"),
        Path(r"C:\Windows\Fonts\simhei.ttf"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"),
    ]
    path = next((candidate for candidate in candidates if candidate.is_file()), None)
    return ImageFont.truetype(str(path), size) if path else ImageFont.load_default(size=size)


def _texts(slide) -> list[str]:
    result = []
    for shape, _, _ in walk_slide_shapes(slide.shapes):
        if shape.has_text_frame and shape.text_frame.text.strip():
            result.append(shape.text_frame.text)
        if getattr(shape, "has_table", False):
            result.extend(
                cell.text
                for row in shape.table.rows
                for cell in row.cells
                if cell.text.strip()
            )
    return result


def _fragment_texts(slide, layout: TemplateSlideSchema | None) -> list[str]:
    """Return narrative text frames while excluding tables, navigation and badge labels."""
    ignored = set()
    if layout is not None:
        ignored = {
            (slot.shape_id, tuple(slot.group_path))
            for slot in layout.slots
            if slot.role in {"navigation_item"}
            or slot.slot_role in {"badge_or_index", "page_number"}
            or slot.role == "slide_title"
        }
    result = []
    for shape, path, _ in walk_slide_shapes(slide.shapes):
        if shape.has_table or not shape.has_text_frame:
            continue
        if (shape.shape_id, tuple(path)) in ignored:
            continue
        text = shape.text_frame.text
        if text.strip():
            result.append(text)
    return result


def run_code_quality_gate(
    pptx_path: Path,
    template_profile: TemplateSchema,
    plan: SlidePlan | None = None,
) -> CodeQualityResult:
    errors: list[str] = []
    warnings: list[str] = []
    try:
        presentation = Presentation(pptx_path)
    except Exception as exc:
        return CodeQualityResult(
            passed=False,
            errors=[f"PPTX 无法重新加载：{type(exc).__name__}"],
        )

    slides = list(presentation.slides)
    layouts = {layout.template_slide_index: layout for layout in template_profile.slides}
    plan_pages = plan.slides if plan is not None else []
    leftover_hits = 0
    truncated_titles = 0
    fragment_blocks = 0
    for slide_index, slide in enumerate(slides):
        for text in _texts(slide):
            leftover_hits += len(_RESIDUAL.findall(text))
        layout = (
            layouts.get(plan_pages[slide_index].template_slide_index)
            if slide_index < len(plan_pages)
            else None
        )
        for text in _fragment_texts(slide, layout):
            fragments = [
                paragraph.strip()
                for paragraph in text.splitlines()
                if 0 < len(paragraph.strip()) < 8
            ]
            if len(fragments) >= 2:
                fragment_blocks += 1
    if leftover_hits:
        errors.append(f"模板残留词 {leftover_hits} 处")
    if fragment_blocks:
        errors.append(f"正文碎词堆叠 {fragment_blocks} 处")

    if plan is not None:
        for page in plan.slides:
            if page.page_number > len(slides):
                continue
            layout = layouts[page.template_slide_index]
            title_slots = {
                slot.slot_id for slot in layout.slots
                if slot.role == "slide_title" or slot.slot_role == "title"
            }
            for slot_id in title_slots:
                fill = page.slot_fills.get(slot_id)
                text = "\n".join(fill.paragraphs) if fill is not None and hasattr(fill, "paragraphs") else ""
                if text.strip() and _ELLIPSIS.search(text.strip()):
                    truncated_titles += 1
                    errors.append(f"第 {page.page_number} 页标题以省略号截断")
    if truncated_titles:
        errors.append(f"标题截断 {truncated_titles} 处")

    stock_hashes = {
        slot.image_sha256
        for slide in template_profile.slides
        for slot in slide.slots
        if slot.must_replace and slot.image_sha256
    }
    unreplaced_stock_photos = 0
    for slide in slides:
        for shape, _, _ in walk_slide_shapes(slide.shapes):
            try:
                digest = sha256(shape.image.blob).hexdigest()
            except (KeyError, ValueError, AttributeError):
                continue
            if digest in stock_hashes:
                unreplaced_stock_photos += 1
    if unreplaced_stock_photos:
        errors.append(f"原模板风景占位图残留 {unreplaced_stock_photos} 张")

    nav_highlight_mismatches = 0
    if plan is not None and template_profile.navigation.items:
        for page, slide in zip(plan.slides, slides):
            layout = layouts[page.template_slide_index]
            nav_slots = [slot for slot in layout.slots if slot.role == "navigation_item"]
            if not nav_slots:
                continue
            active_index = min(page.section_idx, len(template_profile.navigation.items) - 1)
            expected = template_profile.navigation.items[active_index].highlight_bounds_emu
            highlight = next(
                (shape for shape, _, _ in walk_slide_shapes(slide.shapes) if shape.name == "Navigation highlight"),
                None,
            )
            if expected is None or highlight is None:
                nav_highlight_mismatches += 1
                continue
            actual = (highlight.left, highlight.top, highlight.width, highlight.height)
            if actual != tuple(int(value) for value in expected):
                nav_highlight_mismatches += 1
    if nav_highlight_mismatches:
        errors.append(f"导航高亮错位 {nav_highlight_mismatches} 页")

    notes = [
        slide.notes_slide.notes_text_frame.text
        for slide in slides
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()
    ]
    notes_ratio = len(notes) / max(1, len(slides))
    if plan is not None and plan.enable_speaker_notes and notes_ratio < 0.8:
        warnings.append(f"讲稿覆盖率仅 {notes_ratio:.0%}")

    return CodeQualityResult(
        passed=not errors,
        errors=list(dict.fromkeys(errors)),
        warnings=warnings,
        reloaded_slides=len(slides),
        leftover_hits=leftover_hits,
        truncated_titles=truncated_titles,
        unreplaced_stock_photos=unreplaced_stock_photos,
        nav_highlight_mismatches=nav_highlight_mismatches,
        fragment_blocks=fragment_blocks,
        notes_populated_ratio=round(notes_ratio, 3),
    )


def build_contact_sheets(images: list[bytes], *, max_pages: int = 12) -> list[bytes]:
    """Create readable [P01]-labelled grids, never putting more than 12 pages on one sheet."""
    sheets: list[bytes] = []
    thumb_w, thumb_h = 640, 360
    label_h = 54
    gap = 20
    cols = 3
    for first in range(0, len(images), max_pages):
        batch = images[first:first + max_pages]
        rows = math.ceil(len(batch) / cols)
        sheet = Image.new(
            "RGB",
            (cols * thumb_w + (cols + 1) * gap, rows * (thumb_h + label_h) + (rows + 1) * gap),
            "#E9EEF6",
        )
        draw = ImageDraw.Draw(sheet)
        font = _font(26)
        for offset, raw in enumerate(batch):
            page_number = first + offset + 1
            with Image.open(BytesIO(raw)) as source:
                image = source.convert("RGB")
                image.thumbnail((thumb_w, thumb_h))
                cell_x = gap + (offset % cols) * (thumb_w + gap)
                cell_y = gap + (offset // cols) * (thumb_h + label_h + gap)
                canvas = Image.new("RGB", (thumb_w, thumb_h), "white")
                canvas.paste(
                    image,
                    ((thumb_w - image.width) // 2, (thumb_h - image.height) // 2),
                )
                sheet.paste(canvas, (cell_x, cell_y + label_h))
                draw.rectangle((cell_x, cell_y, cell_x + 132, cell_y + 42), fill="#14233E")
                draw.text((cell_x + 12, cell_y + 5), f"[P{page_number:02d}]", "white", font=font)
        buffer = BytesIO()
        sheet.save(buffer, "PNG", optimize=True)
        sheets.append(buffer.getvalue())
    return sheets


def _review_prompt(review: ContactSheetReview | None = None) -> str:
    return (
        "你是最终 PPT 出厂质检员。检查完整 Contact Sheet，每格左上角标有 [P01] 等页码。"
        "只报告真实可见的高风险或中风险缺陷：文字溢出、遮挡、低对比、异常空白、"
        "原风景占位图残留、导航高亮错位。不要评价设计偏好。"
        "严格返回 JSON：overall_pass 为布尔值；defects 每项包含 slide_num、"
        "severity=high|medium、issue_type、description、repair_action。"
        "repair_action 只能为 trim_text_25pct、shrink_font_2pt、switch_layout、"
        "regenerate_visual、fix_nav_highlight。"
    )


def review_contact_sheets(client, images: list[bytes]) -> list[ContactSheetReview]:
    reviews = []
    for sheet in build_contact_sheets(images):
        reviews.append(client.complete(
            _review_prompt(), ContactSheetReview, kind="vlm", image=sheet,
        ))
    return reviews


def run_visual_reflection_loop(
    pptx_path: Path,
    template_profile: TemplateSchema,
    plan: SlidePlan,
    client,
    render: Callable[[Path], list[bytes]],
    rebuild: Callable[[], None],
    repair: Callable[[ContactSheetReview, CodeQualityResult, int], bool],
) -> ReflectionResult:
    result = ReflectionResult()
    code_quality = run_code_quality_gate(pptx_path, template_profile, plan)
    result.code_quality = code_quality
    previous_signature = None
    for round_number in range(1, MAX_HEAL_ROUNDS + 1):
        try:
            reviews = review_contact_sheets(client, render(pptx_path))
        except Exception as exc:
            result.warnings.append(f"第 {round_number} 轮 Contact Sheet 复核不可用：{type(exc).__name__}")
            break
        result.reviews.extend(reviews)
        result.latest_reviews = reviews
        signature = tuple(
            (defect.slide_num, defect.issue_type, defect.severity)
            for review in reviews for defect in review.defects
        )
        if code_quality.passed and all(review.overall_pass for review in reviews):
            break
        if signature and signature == previous_signature:
            result.warnings.append("视觉缺陷在复核间未变化，已停止自愈以避免循环")
            break
        previous_signature = signature
        high_or_code_failure = code_quality is not None and not code_quality.passed
        high_defects = [
            defect for review in reviews for defect in review.defects
            if defect.severity == "high"
        ]
        if not high_or_code_failure and not high_defects:
            break
        changed = repair(
            ContactSheetReview(
                overall_pass=all(review.overall_pass for review in reviews),
                defects=[defect for review in reviews for defect in review.defects],
            ),
            code_quality,
            round_number,
        )
        result.rounds = round_number
        if not changed:
            result.warnings.append("没有可安全执行的定向修复，已保留当前最佳版本")
            break
        rebuild()
        code_quality = run_code_quality_gate(pptx_path, template_profile, plan)
        result.code_quality = code_quality
    return result

