from hashlib import sha256
from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

from core.qc_reflector import ContactSheetReview, VisualDefect
from src.models import (
    QAIssue, QAReport, SlidePagePlan, SlidePlan, SourceBundle,
    TemplateSchema, TemplateSlideSchema, TemplateSlot, TextFill,
)
from src.rendering import RenderUnavailable
from src.visual_qa import _contact_sheet_reports, run_visual_qa


START = "年度营收在第四季度最终实现增长18.4%，核心客户续约率保持稳定。"
SHORT = "第四季度营收增长18.4%，核心客户续约率稳定。"


class QAClient:
    def __init__(self, reports=(), revisions=(), available=True):
        self.reports = iter(reports)
        self.revisions = iter(revisions)
        self.prompts = []
        self.has_vision = available

    def available(self, kind):
        assert kind == "vlm"
        return self.has_vision

    def complete(self, prompt, expected, *, kind="llm", image=None):
        self.prompts.append((expected, kind, image))
        if expected is TextFill:
            return TextFill(paragraphs=[next(self.revisions)])
        return next(self.reports)


def make_files(tmp_path, pages=1, add_picture=False):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    text = slide.shapes.add_textbox(0, 0, Inches(4), Inches(1))
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "样板文字"
    run.font.size = Pt(16)
    slots = [
        TemplateSlot(
            shape_id=text.shape_id, slot_id="body", slot_type="text", role="body",
            max_chars=60, max_bullets=1, sample_text=run.text,
        ),
    ]
    if add_picture:
        file = BytesIO()
        Image.new("RGB", (200, 200)).save(file, format="PNG")
        photo = slide.shapes.add_picture(file, Inches(5), Inches(1), Inches(2), Inches(2))
        slots.append(TemplateSlot(shape_id=photo.shape_id, slot_id="photo", slot_type="image", role="visual"))

    template = tmp_path / "template.pptx"
    prs.save(template)
    schema = TemplateSchema(
        template_name=template.name,
        template_sha256=sha256(template.read_bytes()).hexdigest(),
        slide_width_emu=prs.slide_width,
        slide_height_emu=prs.slide_height,
        slides=[TemplateSlideSchema(template_slide_index=0, layout_type="body", semantic_role="正文", slots=slots)],
    )
    plan = SlidePlan(
        deck_title="示例",
        slides=[
            SlidePagePlan(page_number=n, template_slide_index=0, slot_fills={"body": TextFill(paragraphs=[START])})
            for n in range(1, pages + 1)
        ],
    )
    return template, schema, SourceBundle(bundle_id="test"), plan, tmp_path / "output.pptx"


def report(page, slot="body", kind="text_overflow", severity="low"):
    issues = [] if slot is None else [QAIssue(
        slot_id=slot, issue_type=kind, severity=severity, suggestion="精简约 25%",
    )]
    return QAReport(page_number=page, passed=not issues, issues=issues)


def test_qa_shortens_then_reduces_only_flagged_slot(tmp_path, monkeypatch):
    args = make_files(tmp_path, pages=2)
    events = []

    def render(path):
        assert path.is_file()
        events.append(("render", None, None))
        return [b"first", b"second"]

    monkeypatch.setattr("src.visual_qa.render_slides", render)
    client = QAClient(
        reports=[report(1), report(2, None), report(1), report(1, None)],
        revisions=[SHORT],
    )
    result = run_visual_qa(*args, client=client, max_qa_rounds=2, progress=lambda *event: events.append(event))
    assert result.status == "passed"
    assert result.rounds == 2
    assert result.font_reductions == {(1, "body"): 1.5}
    assert args[3].slides[0].slot_fills["body"].paragraphs == [START]
    output = Presentation(args[-1])
    first = output.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    second = output.slides[1].shapes[0].text_frame.paragraphs[0].runs[0]
    assert (first.text, first.font.size) == (SHORT, Pt(14.5))
    assert (second.text, second.font.size) == (START, Pt(16))
    assert [image for model, _, image in client.prompts if model is QAReport] == [
        b"first", b"second", b"first", b"first",
    ]
    assert events[0][0] == "render"
    assert [event[1:] for event in events[1:4]] == [(0, 2), (1, 2), (2, 2)]
    assert events.index(("正在生成并渲染第 1 轮候选稿", None, None)) < events.index(
        ("第 1 轮候选稿已渲染，开始复检", 0, 1)
    )
    assert ("第 2 轮已处理第 1 页的复检", 1, 1) in events


def test_qa_rejects_changed_numbers_and_retains_best_when_font_fails(tmp_path, monkeypatch):
    args = make_files(tmp_path)
    monkeypatch.setattr("src.visual_qa.render_slides", lambda path: [b"slide"])
    client = QAClient(reports=[report(1, severity="low"), report(1, severity="high")], revisions=[
        SHORT.replace("18.4%", "18.9%"),
    ])
    result = run_visual_qa(*args, client=client, max_qa_rounds=2)
    assert result.status == "failed"
    assert result.rounds == 2
    assert result.font_reductions == {}
    assert result.reports[0].issues[0].severity == "low"
    assert result.plan.slides[0].slot_fills["body"].paragraphs == [START]
    output = Presentation(args[-1])
    assert output.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.size == Pt(16)


def test_qa_removes_confirmed_template_placeholders(tmp_path, monkeypatch):
    args = make_files(tmp_path, add_picture=True)
    args[3].slides[0].slot_fills["body"] = TextFill(paragraphs=["样板文字"])
    monkeypatch.setattr("src.visual_qa.render_slides", lambda path: [b"slide"])
    issues = [
        report(1, "photo", "placeholder_leak").issues[0],
        report(1, "body", "placeholder_leak").issues[0],
    ]
    client = QAClient(reports=[QAReport(page_number=1, passed=False, issues=issues), report(1, None)])
    result = run_visual_qa(*args, client=client, max_qa_rounds=2)
    assert result.status == "passed"
    assert result.removed_images == {(1, "photo")}
    output = Presentation(args[-1])
    assert len(output.slides[0].shapes) == 1
    assert output.slides[0].shapes[0].text_frame.text == ""


def test_qa_degrades_when_renderer_or_model_is_unavailable(tmp_path, monkeypatch):
    args = make_files(tmp_path)
    events = []
    progress = lambda *event: events.append(event)

    def render_unavailable(path):
        raise RenderUnavailable("LibreOffice 不可用")

    monkeypatch.setattr("src.visual_qa.render_slides", render_unavailable)
    result = run_visual_qa(*args, client=QAClient(), max_qa_rounds=2, progress=progress)
    assert result.status == "skipped"
    assert "LibreOffice 不可用" in result.warnings[0]
    assert args[-1].is_file()

    result = run_visual_qa(*args, client=QAClient(available=False), max_qa_rounds=2, progress=progress)
    assert result.status == "skipped"
    assert "VLM" in result.warnings[0]
    assert events == []


def test_qa_rejects_mismatched_slot_and_does_not_modify_output(tmp_path, monkeypatch):
    args = make_files(tmp_path)
    monkeypatch.setattr("src.visual_qa.render_slides", lambda path: [b"slide"])
    result = run_visual_qa(*args, client=QAClient(reports=[report(1, "unrelated")]), max_qa_rounds=2)
    assert result.status == "skipped"
    assert not result.reports
    assert "未知槽位" in result.warnings[0]
    assert Presentation(args[-1]).slides[0].shapes[0].text_frame.text == START


def test_contact_sheet_defects_map_to_qa_issues(tmp_path):
    _, schema, _, plan, _ = make_files(tmp_path)
    review = ContactSheetReview(
        overall_pass=False,
        defects=[VisualDefect(
            slide_num=1,
            severity="medium",
            issue_type="text_overflow",
            description="正文超出文本框",
            repair_action="trim_text_25pct",
        )],
    )
    reports, warnings = _contact_sheet_reports(
        [review],
        plan,
        schema,
    )
    assert not warnings
    assert reports[0].issues[0].slot_id == "body"
    assert reports[0].issues[0].issue_type == "text_overflow"
    assert "trim_text_25pct" in reports[0].issues[0].suggestion


def test_contact_sheet_failure_without_defects_is_not_treated_as_pass(tmp_path):
    _, schema, _, plan, _ = make_files(tmp_path)
    reports, warnings = _contact_sheet_reports(
        [ContactSheetReview(overall_pass=False, defects=[])],
        plan,
        schema,
    )
    assert reports[0].passed is False
    assert "没有提供可定位的缺陷" in warnings[0]
