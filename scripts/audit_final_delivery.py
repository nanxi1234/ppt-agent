"""Audit a delivered deck against its template schema and saved slide plan."""

from __future__ import annotations

import argparse
from hashlib import sha256
import json
from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from src.layout_audit import audit_pptx_layout
from src.models import SlidePlan, TableFill, TemplateSchema
from src.pptx_geometry import walk_slide_shapes


FORBIDDEN = ("…", "...", "[学校", "[姓名", "[专业", "[导师", "请在此", "模板第一段")


def audit(deck: Path, schema_path: Path, plan_path: Path) -> dict:
    schema = TemplateSchema.model_validate_json(schema_path.read_text(encoding="utf-8"))
    plan = SlidePlan.model_validate_json(plan_path.read_text(encoding="utf-8"))
    presentation = Presentation(deck)
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    titles = []
    text_values = []
    table_shapes = []
    picture_shapes = []
    for page, slide in zip(plan.slides, presentation.slides):
        layout = layouts[page.template_slide_index]
        title_slots = {
            slot.slot_id for slot in layout.slots
            if slot.role in {"slide_title", "title", "cover_title", "section_title"}
        }
        title_fill = next(
            (fill for slot_id, fill in page.slot_fills.items() if slot_id in title_slots and fill.type == "text"),
            None,
        )
        titles.append(
            " ".join(title_fill.paragraphs) if title_fill is not None
            else page.rationale
        )
        for shape, _, _ in walk_slide_shapes(slide.shapes):
            if shape.has_text_frame and shape.text_frame.text.strip():
                text_values.append(shape.text_frame.text.strip())
            if shape.has_table:
                table_shapes.append({
                    "page": page.page_number,
                    "rows": len(shape.table.rows),
                    "columns": len(shape.table.columns),
                })
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                picture_shapes.append({"page": page.page_number, "shape_id": shape.shape_id})
    agenda_layouts = {
        slide.template_slide_index: [slot.sample_text for slot in slide.slots if slot.slot_role == "badge_or_index"]
        for slide in schema.slides if slide.layout_type == "agenda"
    }
    agenda_pages = [
        {"page": page.page_number, "badges": agenda_layouts[page.template_slide_index]}
        for page in plan.slides if page.template_slide_index in agenda_layouts
    ]
    forbidden_hits = [
        {"text": value, "matches": [token for token in FORBIDDEN if token in value]}
        for value in text_values
        if any(token in value for token in FORBIDDEN)
    ]
    with ZipFile(deck) as archive:
        bad_entry = archive.testzip()
        entries = set(archive.namelist())
        ooxml = {
            "bad_zip_entry": bad_entry,
            "presentation_xml": "ppt/presentation.xml" in entries,
            "slide_count": len([name for name in entries if name.startswith("ppt/slides/slide") and name.endswith(".xml")]),
        }
    issues = audit_pptx_layout(deck, schema)
    return {
        "status": "passed" if not bad_entry and not forbidden_hits and not issues else "review",
        "file": str(deck),
        "sha256": sha256(deck.read_bytes()).hexdigest(),
        "bytes": deck.stat().st_size,
        "slide_count": len(presentation.slides),
        "plan_slide_count": len(plan.slides),
        "titles": titles,
        "empty_titles": sum(not title for title in titles),
        "forbidden_text_hits": forbidden_hits,
        "tables": table_shapes,
        "planned_tables": sum(
            isinstance(fill, TableFill) for page in plan.slides for fill in page.slot_fills.values()
        ),
        "pictures": picture_shapes,
        "agenda_pages": agenda_pages,
        "ooxml": ooxml,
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


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--deck", type=Path, required=True)
    parser.add_argument("--schema", type=Path, required=True)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    report = audit(args.deck, args.schema, args.plan)
    args.out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
