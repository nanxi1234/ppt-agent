"""Prepare grounded visuals, deterministic charts, and Chinese speaker notes."""

from __future__ import annotations

import re
from hashlib import md5, sha256
from pathlib import Path
from typing import Literal

from PIL import Image

from core.chart_sandbox import ChartSandboxEngine, ChartSeries, ChartSpec
from core.hero_visual import HeroVisualEngine

from .models import (
    ImageAsset,
    ImageFill,
    SlidePagePlan,
    SlidePlan,
    SourceBundle,
    TableFill,
    TemplateSchema,
    TemplateSlideSchema,
    TextFill,
    VisualRoute,
)

_NUMBER = re.compile(r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?")
_UNIT = re.compile(r"%|％|ms|s|秒|分钟|小时|天|倍|x|×|万元|亿元|元", re.I)


def _title(page: SlidePagePlan, layout: TemplateSlideSchema) -> str:
    title_ids = {slot.slot_id for slot in layout.slots if slot.role == "slide_title"}
    for slot_id, fill in page.slot_fills.items():
        if slot_id in title_ids and isinstance(fill, TextFill) and fill.paragraphs:
            return " ".join(fill.paragraphs)[:80]
    return page.rationale[:80] or "研究进展"


def _page_lines(page: SlidePagePlan) -> list[str]:
    lines: list[str] = []
    for fill in page.slot_fills.values():
        if isinstance(fill, TextFill):
            lines.extend(line.strip() for line in fill.paragraphs if line.strip())
        elif isinstance(fill, TableFill):
            lines.extend(cell.strip() for row in [fill.headers, *fill.rows] for cell in row if cell.strip())
    return list(dict.fromkeys(lines))


def speaker_notes_for_page(page: SlidePagePlan, layout: TemplateSlideSchema) -> str:
    title = _title(page, layout)
    lines = _page_lines(page)
    content = "；".join(lines[:6])
    if layout.layout_type == "cover":
        text = (
            f"各位老师、同学好，我将围绕“{title}”汇报本阶段研究。"
            "汇报会先说明问题背景和核心目标，再介绍方法设计、实验验证与结果分析，"
            "最后总结主要贡献、应用价值与后续工作。页面中的结论均来自原文资料与可核对数据。"
        )
    elif layout.layout_type == "closing":
        text = "以上是本研究的核心内容。最后我会简要回顾问题、方法与主要结论，并说明当前边界和后续计划。感谢各位老师与同学，下面请批评指正。"
    else:
        evidence_clause = f"本页重点包括{content}。" if content else ""
        text = (
            f"本页围绕“{title}”展开。先说明这一部分要回答的研究问题，"
            f"{evidence_clause}"
            "随后结合页面中的文字、表格或图示解释证据之间的关系，避免只罗列结论。"
            "最后交代该结果的适用范围与下一步验证方向，为后续章节建立清晰过渡。"
        )
    text = re.sub(r"\s+", "", text)
    if len(text) > 180:
        cut = max(text.rfind(mark, 0, 181) for mark in "。；")
        text = text[:cut + 1] if cut >= 100 else text[:180]
    if len(text) < 120:
        text += "这一页的汇报会保持事实与来源对应，并把复杂信息拆成听众容易理解的步骤。"
    return text[:180]


def _numeric(value: str) -> float | None:
    match = _NUMBER.search(value.replace(",", ""))
    return float(match.group(0)) if match else None


def chart_spec_from_table(
    table: TableFill,
    *,
    title: str,
    width_in: float,
    height_in: float,
    palette: list[str],
) -> ChartSpec | None:
    if not table.headers or not table.rows or len(table.headers) < 2:
        return None
    categories = [row[0] if row else f"项目 {index + 1}" for index, row in enumerate(table.rows)]
    series = []
    for column, header in enumerate(table.headers[1:], 1):
        values = [_numeric(row[column]) if column < len(row) else None for row in table.rows]
        if values and all(value is not None for value in values):
            series.append(ChartSeries(name=header, values=[float(value) for value in values]))
    if not series:
        return None
    kind = "horizontal_bar_delta" if len(categories) > 4 or any(len(item) > 12 for item in categories) else "grouped_bar"
    return ChartSpec(
        kind=kind,
        title=title,
        categories=categories,
        series=series[:6],
        width_in=width_in,
        height_in=height_in,
        palette=palette,
    )


def decorate_plan(plan: SlidePlan, schema: TemplateSchema, bundle: SourceBundle) -> SlidePlan:
    """Attach routes, chapter position, layout metadata and notes before HITL review."""
    assets = {image.image_id: image for image in bundle.images}
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    labels = list(plan.navigation_labels)
    if not labels:
        labels = [item.label for item in schema.navigation.items]
    if not labels:
        labels = [
            "研究背景", "核心问题", "方法设计", "实验分析", "结论展望"
        ]
        labels = labels[:max(1, min(5, len(labels)))]
    content_indexes = [
        index for index, page in enumerate(plan.slides)
        if layouts[page.template_slide_index].layout_type not in {"cover", "agenda", "closing"}
    ]
    chunk = max(1, (len(content_indexes) + len(labels) - 1) // max(1, len(labels)))
    section_by_index = {
        page_index: min(len(labels) - 1, ordinal // chunk)
        for ordinal, page_index in enumerate(content_indexes)
    }
    pages = []
    for index, page in enumerate(plan.slides):
        layout = layouts[page.template_slide_index]
        image_fill = next(
            (fill for fill in page.slot_fills.values() if isinstance(fill, ImageFill)),
            None,
        )
        if image_fill and image_fill.image_id in assets:
            image = assets[image_fill.image_id]
            route = VisualPipeline._route_for_image(image)
        elif any(isinstance(fill, TableFill) and fill.rows for fill in page.slot_fills.values()):
            route = "native_table_or_chart"
        else:
            route = page.visual_route
        pages.append(page.model_copy(update={
            "visual_route": route,
            "layout_archetype": page.layout_archetype or layout.visual_archetype,
            "section_idx": section_by_index.get(index, 0),
            "speaker_notes": page.speaker_notes or speaker_notes_for_page(page, layout),
        }))
    return plan.model_copy(update={"slides": pages, "navigation_labels": labels})


class VisualPipeline:
    def __init__(
        self,
        work_dir: Path,
        *,
        chart_engine: ChartSandboxEngine | None = None,
        hero_engine: HeroVisualEngine | None = None,
    ):
        self.work_dir = Path(work_dir)
        self.chart_engine = chart_engine or ChartSandboxEngine()
        self.hero_engine = hero_engine or HeroVisualEngine()

    @staticmethod
    def _route_for_image(image: ImageAsset) -> VisualRoute:
        if image.visual_origin == "chart_sandbox":
            return "sandbox_chart"
        if image.visual_origin in {"ai_concept", "fallback_concept"}:
            return "ai_concept_illustration"
        return "paper_figure"

    def _add_image(
        self,
        bundle: SourceBundle,
        path: Path,
        *,
        origin: Literal["chart_sandbox", "ai_concept", "fallback_concept"],
        slide_index: int,
        caption: str,
    ) -> ImageAsset:
        raw = path.read_bytes()
        digest_md5 = md5(raw, usedforsecurity=False).hexdigest()
        existing = next((image for image in bundle.images if image.md5 == digest_md5), None)
        if existing:
            return existing
        with Image.open(path) as image:
            width, height = image.size
        source_id = bundle.sources[0].source_id if bundle.sources else "generated"
        asset = ImageAsset(
            image_id=f"img_{digest_md5}",
            source_id=source_id,
            local_path=str(path.resolve()),
            md5=digest_md5,
            sha256=sha256(raw).hexdigest(),
            width=width,
            height=height,
            aspect_ratio=width / height,
            caption=caption,
            visual_origin=origin,
            generated_for_slide=slide_index,
        )
        bundle.images.append(asset)
        return asset

    def prepare(
        self,
        schema: TemplateSchema,
        bundle: SourceBundle,
        plan: SlidePlan,
        *,
        allow_remote_visuals: bool = True,
    ) -> SlidePlan:
        layouts = {slide.template_slide_index: slide for slide in schema.slides}
        palette = [
            color for name, color in schema.theme_colors.items()
            if name in {"accent1", "accent2", "accent3", "dk2", "lt2"}
        ] or ["#2855A3", "#4F8EF7", "#91B8EE", "#65758B", "#EAF2FF"]
        concepts = sum(
            image.visual_origin in {"ai_concept", "fallback_concept"}
            for image in bundle.images
        )
        pages = []
        for page in plan.slides:
            layout = layouts[page.template_slide_index]
            fills = dict(page.slot_fills)
            image_slots = [slot for slot in layout.slots if slot.slot_type == "image"]
            if page.visual_route == "editable_diagram" and (
                page.diagram_spec is not None or page.svg_content
            ):
                pages.append(page.model_copy(update={
                    "slot_fills": fills,
                    "layout_archetype": layout.visual_archetype,
                    "speaker_notes": page.speaker_notes or speaker_notes_for_page(page, layout),
                }))
                continue
            table_fill = next(
                (fill for fill in fills.values() if isinstance(fill, TableFill) and fill.rows and fill.headers),
                None,
            )
            has_image = any(isinstance(fill, ImageFill) for fill in fills.values())

            if table_fill and image_slots and has_image is False and not any(
                slot.slot_type == "table" for slot in layout.slots
            ):
                slot = min(
                    image_slots,
                    key=lambda item: abs(
                        (item.aspect_ratio or 16 / 9) - 16 / 9
                    ),
                )
                spec = chart_spec_from_table(
                    table_fill,
                    title=_title(page, layout),
                    width_in=slot.width_in or 6.4,
                    height_in=slot.height_in or 3.6,
                    palette=palette,
                )
                if spec:
                    target = self.work_dir / "visuals" / f"page-{page.page_number:02d}-chart.png"
                    self.chart_engine.render(spec, target)
                    asset = self._add_image(
                        bundle, target, origin="chart_sandbox",
                        slide_index=layout.template_slide_index, caption=_title(page, layout),
                    )
                    fills[slot.slot_id] = ImageFill(image_id=asset.image_id, fit_mode="contain")
                    has_image = True

            image_fill = next(
                (fill for fill in fills.values() if isinstance(fill, ImageFill)),
                None,
            )
            if image_fill is not None:
                asset = next(image for image in bundle.images if image.image_id == image_fill.image_id)
                route = self._route_for_image(asset)
            elif any(slot.must_replace for slot in image_slots):
                target_slot = next(slot for slot in image_slots if slot.must_replace)
                target = self.work_dir / "visuals" / f"page-{page.page_number:02d}-concept.png"
                remote_allowed = allow_remote_visuals and concepts < 4
                result = self.hero_engine.generate_concept(
                    _title(page, layout),
                    _page_lines(page)[:3],
                    palette,
                    (target_slot.width_in or 6.4, target_slot.height_in or 3.6),
                    target,
                    allow_remote=remote_allowed,
                )
                asset = self._add_image(
                    bundle,
                    result.path,
                    origin="fallback_concept" if result.used_fallback else "ai_concept",
                    slide_index=layout.template_slide_index,
                    caption=_title(page, layout),
                )
                fills[target_slot.slot_id] = ImageFill(image_id=asset.image_id, fit_mode="cover")
                route = "ai_concept_illustration"
                concepts += 1
            elif table_fill is not None:
                route = "native_table_or_chart"
            else:
                route = "native_table_or_chart"

            pages.append(page.model_copy(update={
                "slot_fills": fills,
                "visual_route": route,
                "layout_archetype": layout.visual_archetype,
                "speaker_notes": page.speaker_notes or speaker_notes_for_page(page, layout),
            }))
        return decorate_plan(plan.model_copy(update={"slides": pages}), schema, bundle)

