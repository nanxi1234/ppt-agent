"""Build a concise delivery deck from a completed plan while restoring source figures."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from src.layout_audit import audit_pptx_layout
from src.models import ImageFill, SlidePagePlan, SlidePlan, SourceBundle, TableFill, TemplateSchema, TextFill
from src.pptx_builder import build_pptx
from src.text_overflow import text_limit


def _figure_sections(bundle: SourceBundle) -> list[tuple[str, str]]:
    result = []
    for section in bundle.sections:
        first = next((line.strip() for line in section.content_markdown.splitlines() if line.strip()), "")
        if first.lower().startswith("figure "):
            result.append((section.section_id, first))
    return result


def _fits(text: str, slot) -> bool:
    limit = text_limit(slot)
    return limit is None or len(text) <= limit


def _fill_text(slots, fills: dict, labels: list[str], bodies: list[str]) -> None:
    label_slots = sorted(
        (slot for slot in slots if slot.slot_type == "text" and slot.slot_role == "left_panel_title"),
        key=lambda slot: ((slot.bounds_emu or (0, 0, 0, 0))[1], (slot.bounds_emu or (0, 0, 0, 0))[0]),
    )
    body_slots = sorted(
        (slot for slot in slots if slot.slot_type == "text" and slot.slot_role == "body_slot"),
        key=lambda slot: ((slot.bounds_emu or (0, 0, 0, 0))[1], (slot.bounds_emu or (0, 0, 0, 0))[0]),
    )
    for slot, text in zip(label_slots, labels):
        if _fits(text, slot):
            fills[slot.slot_id] = TextFill(paragraphs=[text])
    for slot, text in zip(body_slots, bodies):
        if _fits(text, slot):
            fills[slot.slot_id] = TextFill(paragraphs=[text])


def build(template: Path, schema_path: Path, bundle_path: Path, plan_path: Path, output: Path) -> dict:
    schema = TemplateSchema.model_validate_json(schema_path.read_text(encoding="utf-8"))
    bundle = SourceBundle.model_validate_json(bundle_path.read_text(encoding="utf-8"))
    plan = SlidePlan.model_validate_json(plan_path.read_text(encoding="utf-8"))
    figures = _figure_sections(bundle)
    candidates = [
        slide for slide in schema.slides
        if slide.usable and slide.layout_type != "closing"
        and sum(slot.slot_type == "image" for slot in slide.slots) >= min(3, len(bundle.images))
        and sum(slot.slot_type == "text" and slot.slot_role == "body_slot" for slot in slide.slots) >= 2
        and any(slot.role in {"slide_title", "title", "cover_title", "section_title"} for slot in slide.slots)
    ]
    if not candidates:
        raise ValueError("No image-and-text template layout can hold the selected source figures")
    layout = max(
        candidates,
        key=lambda slide: (
            sum(slot.slot_type == "image" for slot in slide.slots),
            sum((slot.bounds_emu or (0, 0, 0, 0))[2] * (slot.bounds_emu or (0, 0, 0, 0))[3]
                for slot in slide.slots if slot.slot_type == "image"),
        ),
    )
    title_slot = next(
        slot for slot in layout.slots
        if slot.slot_type == "text" and slot.role in {"slide_title", "title", "cover_title", "section_title"}
    )
    fills = {title_slot.slot_id: TextFill(paragraphs=["论文原图与关键证据"])}
    _fill_text(
        layout.slots,
        fills,
        ["机制对比", "偏好与安全"],
        [
            "PPO对GAE系数更敏感，调参后表现接近GRPO。",
            "ChatbotArena风格控制排名与安全评估共同反映偏好和风险边界。",
        ],
    )
    image_slots = sorted(
        (slot for slot in layout.slots if slot.slot_type == "image"),
        key=lambda slot: ((slot.bounds_emu or (0, 0, 0, 0))[1], (slot.bounds_emu or (0, 0, 0, 0))[0]),
    )
    selected_images = bundle.images[:len(image_slots)]
    for slot, image in zip(image_slots, selected_images):
        fills[slot.slot_id] = ImageFill(image_id=image.image_id)

    first_visual = next(
        (
            index for index, page in enumerate(plan.slides)
            if any(isinstance(fill, (TableFill, ImageFill)) for fill in page.slot_fills.values())
        ),
        len(plan.slides),
    )
    last_agenda = max(
        (index for index, page in enumerate(plan.slides[:first_visual])
         if next(slide for slide in schema.slides if slide.template_slide_index == page.template_slide_index).layout_type == "agenda"),
        default=0,
    )
    text_run = [
        index for index in range(last_agenda + 1, first_visual)
        if not any(isinstance(fill, (TableFill, ImageFill)) for fill in plan.slides[index].slot_fills.values())
    ]
    if len(text_run) > 1:
        replace = text_run[1:]
        new_pages = []
        inserted = False
        for index, page in enumerate(plan.slides):
            if index in replace:
                if not inserted:
                    new_pages.append(SlidePagePlan(
                        page_number=1,
                        template_slide_index=layout.template_slide_index,
                        rationale="将论文原图与对应证据集中展示，替换低信息文本页",
                        slot_fills=fills,
                    ))
                    inserted = True
                continue
            new_pages.append(page)
        plan = plan.model_copy(update={"slides": new_pages})

    plan = plan.model_copy(update={
        "slides": [
            page.model_copy(update={"page_number": number})
            for number, page in enumerate(plan.slides, 1)
        ],
    })
    output.parent.mkdir(parents=True, exist_ok=True)
    build_pptx(template, schema, bundle, plan, output)
    issues = audit_pptx_layout(output, schema)
    (output.parent / "slide_plan_final.json").write_text(
        plan.model_dump_json(indent=2), encoding="utf-8",
    )
    report = {
        "status": "passed" if not issues else "failed",
        "page_count": len(plan.slides),
        "source_image_count": len(bundle.images),
        "planned_image_ids": [image.image_id for image in selected_images],
        "figure_captions": [text for _, text in figures[:3]],
        "removed_text_page_indexes": [index + 1 for index in replace] if len(text_run) > 1 else [],
        "layout_issues": [
            {
                "page_number": issue.page_number,
                "issue_type": issue.issue_type,
                "shape_id": issue.shape_id,
                "detail": issue.detail,
            }
            for issue in issues
        ],
    }
    (output.parent / "delivery_qa.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8",
    )
    return report


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--schema", type=Path, required=True)
    parser.add_argument("--bundle", type=Path, required=True)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    report = build(args.template, args.schema, args.bundle, args.plan, args.out)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
