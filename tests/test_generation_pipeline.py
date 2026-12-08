from unittest.mock import Mock

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from src import rendering
from src.models import (
    Outline, OutlinePage, QAIssue, QAReport, SlidePagePlan, SourceBundle,
    SourceRecord, SourceSection, TextFill,
)
from src.planner import plan_deck
from src.template_analyzer import analyze_template
from src.visual_qa import run_visual_qa


def test_planning_qa_repair_and_real_render_roundtrip(tmp_path):
    if not (rendering.shutil.which("soffice") or rendering.shutil.which("libreoffice")) or any(
        not rendering.shutil.which(tool) for tool in ("pdfinfo", "pdftoppm")
    ):
        pytest.skip("LibreOffice and Poppler are required for this optional integration test")

    template = tmp_path / "template.pptx"
    prs = Presentation()
    page = prs.slides.add_slide(prs.slide_layouts[6])
    shape = page.shapes.add_textbox(Inches(1), Inches(2), Inches(7), Inches(2))
    run = shape.text_frame.paragraphs[0].add_run()
    run.font.size = Pt(18)
    run.text = "此处用一段正文描述客户满意度变化、系统升级效果和历史工单的流程优化。"
    prs.save(template)
    schema = analyze_template(template, tmp_path / "schema.json", no_vlm=True)
    slot = schema.slides[0].slots[0]
    original = "客户满意度提升18%，同时针对历史工单实施了新的处理流程。"
    revised = "客户满意度提升18%，历史工单采用新流程。"
    bundle = SourceBundle(bundle_id="test", sources=[
        SourceRecord(source_id="report", origin="fixture.md", source_type="text"),
    ], sections=[
        SourceSection(section_id="sec", source_id="report", title="客户报告", content_markdown=original),
    ])
    client = Mock()
    client.available.return_value = True
    inspected = 0

    def complete(prompt, response_model, **kwargs):
        nonlocal inspected
        if response_model is Outline:
            return Outline(deck_title="客户结果", slides=[
                OutlinePage(title="客户结果", template_slide_index=0, section_ids=["sec"], estimated_chars=len(original)),
            ])
        if response_model is SlidePagePlan:
            return SlidePagePlan(page_number=1, template_slide_index=0, slot_fills={
                slot.slot_id: TextFill(paragraphs=[original]),
            })
        if response_model is TextFill:
            return TextFill(paragraphs=[revised])
        assert response_model is QAReport
        assert kwargs["image"].startswith(b"\x89PNG")
        inspected += 1
        issues = [
            QAIssue(slot_id=slot.slot_id, issue_type="text_overflow", severity="high", suggestion="正文压缩 25%"),
        ] if inspected == 1 else []
        return QAReport(page_number=1, passed=not issues, issues=issues)

    client.complete.side_effect = complete
    plan = plan_deck(schema, bundle, client=client, max_context_chars=80_000)
    output = tmp_path / "final.pptx"
    result = run_visual_qa(template, schema, bundle, plan, output, client=client, max_qa_rounds=2)
    assert result.status == "passed"
    assert result.rounds == 1
    assert result.reports[0].passed
    assert result.plan.slides[0].slot_fills[slot.slot_id].paragraphs == [revised]
    generated = Presentation(output)
    assert generated.slides[0].shapes[0].text_frame.text == revised
    assert generated.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.size == Pt(18)
