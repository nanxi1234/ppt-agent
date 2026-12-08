import json
from pathlib import Path
from time import time
from unittest.mock import Mock
from uuid import uuid4

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

pytest.importorskip("fastapi")
pytest.importorskip("python_multipart")

from fastapi import HTTPException

from src.models import Outline, SlidePagePlan, TextFill
from web import app as trial


def _write_template(path: Path) -> None:
    presentation = Presentation()
    page = presentation.slides.add_slide(presentation.slide_layouts[6])
    shape = page.shapes.add_textbox(Inches(1), Inches(2), Inches(7), Inches(2))
    shape.text_frame.paragraphs[0].add_run().text = "请在此处填入精简后的业务复盘文字，保留报告样式。"
    path.parent.mkdir(parents=True)
    presentation.save(path)


def test_upload_worker_generates_editable_file_and_expires(tmp_path, monkeypatch):
    fake_render = b"\x89PNG\r\n\x1a\npreview"
    monkeypatch.setattr(trial, "render_slides", lambda path: [fake_render])
    manager = trial.TrialJobs(tmp_path / "other")
    manager.stage = Mock(wraps=manager.stage)
    job_id = uuid4().hex
    job = trial.Job(job_id, tmp_path / job_id)
    manager.jobs[job.job_id] = job
    template = job.directory / "inputs" / "template" / "用户模板.pptx"
    _write_template(template)
    source = job.directory / "inputs" / "我的业务.md"
    source.write_text("# 业绩\n北区复购率升至 12.5%。", encoding="utf-8")
    try:
        trial._check_template(template)
        manager.run(job, template, [str(source)], "local", skip_qa=True)
        assert job.status == "completed", job.error
        assert job.page_count == 1
        assert (job.directory / "page-1.png").read_bytes() == fake_render
        generated = Presentation(job.directory / "output.pptx")
        assert "12.5%" in generated.slides[0].shapes[0].text_frame.text
        assert not (job.directory / "inputs").exists()
        assert job.payload()["download_url"].endswith("/download")
        reported = [call.args[1:] for call in manager.stage.call_args_list]
        assert list(dict.fromkeys(event[0] for event in reported)) == ["template", "ingest", "plan", "build", "render"]
        for phase in ("template", "ingest", "render"):
            assert any(event[0] == phase and event[2:] == (0, 1) for event in reported)
            assert any(event[0] == phase and event[2:] == (1, 1) for event in reported)
        assert job.payload()["progress"] == {"phase": "completed", "done": None, "total": None}
        restored = trial.TrialJobs(tmp_path)
        try:
            previous = restored.get(job.job_id)
            assert previous.payload() == job.payload()
            assert (previous.directory / "output.pptx").is_file()
        finally:
            restored.pool.shutdown()
        job.expires_at = time() - 1
        manager.prune()
        with pytest.raises(HTTPException) as expired:
            manager.get(job.job_id)
        assert expired.value.status_code == 404
        assert not job.directory.exists()
    finally:
        manager.pool.shutdown()


def test_interrupted_job_reports_failure_and_removes_uploaded_inputs(tmp_path):
    job_id = uuid4().hex
    job = trial.Job(job_id, tmp_path / job_id)
    inputs = job.directory / "inputs"
    inputs.mkdir(parents=True)
    manager = trial.TrialJobs(tmp_path / "other")
    manager.save(job)
    manager.pool.shutdown()

    restored = trial.TrialJobs(tmp_path)
    try:
        previous = restored.get(job_id)
        assert previous.status == "failed"
        assert "任务完成前停止" in previous.error
        assert not inputs.exists()
    finally:
        restored.pool.shutdown()


def test_awaiting_confirmation_survives_manager_restart(tmp_path):
    job_id = uuid4().hex
    job = trial.Job(
        job_id,
        tmp_path / job_id,
        status="awaiting_confirmation",
        stage="大纲已就绪，请确认页面与视觉路线",
        progress=trial.JobProgress("confirmation"),
        template_file="inputs/template/template.pptx",
        material_files=["inputs/materials/paper.pdf"],
    )
    template = job.directory / job.template_file
    source = job.directory / job.material_files[0]
    template.parent.mkdir(parents=True)
    source.parent.mkdir(parents=True)
    template.write_bytes(b"template")
    source.write_bytes(b"source")
    (job.directory / "assets").mkdir()

    manager = trial.TrialJobs(tmp_path / "other")
    manager.save(job)
    manager.pool.shutdown()

    restored = trial.TrialJobs(tmp_path)
    try:
        previous = restored.get(job_id)
        assert previous.status == "awaiting_confirmation"
        assert template.is_file()
        assert source.is_file()
        assert (job.directory / "assets").is_dir()
    finally:
        restored.pool.shutdown()


def test_confirmation_keeps_first_five_navigation_labels():
    plan = trial.SlidePlan(
        deck_title="导航标签",
        slides=[trial.SlidePagePlan(page_number=1, template_slide_index=0)],
    )
    edited = trial.apply_plan_edits(plan, trial.ConfirmPlanRequest(
        navigation_labels=["一", "二", "三", "四", "五", "六"],
    ))
    assert edited.navigation_labels == ["一", "二", "三", "四", "五"]


def test_rejects_invalid_template(tmp_path):
    broken = tmp_path / "invalid.pptx"
    broken.write_bytes(b"Not a PowerPoint document")
    with pytest.raises(HTTPException) as error:
        trial._check_template(broken)
    assert error.value.status_code == 400


def test_model_upload_still_builds_after_an_overlong_s0_7_rewrite(tmp_path, monkeypatch):
    paragraphs = ["华东可用率99.98%", "于2026-12-05确认"]

    class OverflowModel:
        def __init__(self, settings):
            self.settings = settings

        def available(self, kind):
            return kind == "llm"

        def complete(self, prompt, response_model):
            payload = json.loads(prompt.rsplit("\n\n", 1)[-1])
            if response_model is Outline:
                return Outline.model_validate({
                    "deck_title": "指标复盘", "slides": [{
                        "title": "核心指标", "template_slide_index": 0, "section_ids": ["sec_001"],
                    }],
                })
            if response_model is SlidePagePlan:
                assert {slot["slot_id"] for slot in payload["slots"]} >= {"s0_7", "s0_8"}
                return SlidePagePlan(
                    page_number=1, template_slide_index=0,
                    slot_fills={"s0_7": TextFill(paragraphs=paragraphs)},
                )
            assert response_model is TextFill and payload["slot_id"] == "s0_7"
            return TextFill(paragraphs=paragraphs)

    monkeypatch.setattr(trial, "ModelClient", OverflowModel)
    monkeypatch.setattr(trial, "render_slides", lambda path: [b"preview"])
    manager = trial.TrialJobs(tmp_path)
    job = trial.Job("s0-7", tmp_path / "s0-7")
    template = job.directory / "inputs" / "template" / "example.pptx"
    source = job.directory / "inputs" / "source.md"
    template.parent.mkdir(parents=True)
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    title = slide.shapes.add_textbox(Inches(1), Inches(0.6), Inches(7), Inches(0.8))
    title.text_frame.paragraphs[0].add_run().text = "指标进展情况"
    for index in range(4):
        slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, index * Inches(1), Inches(6), Inches(1), Inches(0.1))
    narrow = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(1), Inches(0.5))
    narrow.text_frame.paragraphs[0].add_run().text = "备注信息栏"
    wide = slide.shapes.add_textbox(Inches(2.5), Inches(2), Inches(6), Inches(2))
    wide.text_frame.paragraphs[0].add_run().text = "模板内用于陈列经营数据、说明时间和列出关键事实的区域"
    wide.text_frame.add_paragraph().add_run().text = "第二条为详细说明"
    deck.save(template)
    source.write_text("# 核心指标\n\n" + "\n".join(paragraphs), encoding="utf-8")

    try:
        manager.run(job, template, [str(source)], "model", skip_qa=True)
        assert job.status == "completed", job.error
        assert job.page_count == 1
        rebuilt = Presentation(job.directory / "output.pptx")
        edited = {shape.shape_id: shape.text_frame.text for shape in rebuilt.slides[0].shapes if shape.has_text_frame}
        assert edited[7] == ""
        assert edited[8] == "\n".join(paragraphs)
    finally:
        manager.pool.shutdown()


def test_confirmation_state_persists_plan_then_builds_after_edits(tmp_path, monkeypatch):
    monkeypatch.setattr(
        trial,
        "render_slides",
        lambda path: [b"preview"] * len(Presentation(path).slides),
    )
    manager = trial.TrialJobs(tmp_path / "jobs")
    job_id = uuid4().hex
    job = trial.Job(job_id, manager.root / job_id)
    template = job.directory / "inputs" / "template" / "paper-template.pptx"
    source = job.directory / "inputs" / "paper.md"
    _write_template(template)
    source.parent.mkdir(parents=True, exist_ok=True)
    source.write_text("# 实验结果\n\n完整模型准确率达到 95.2%，较基线提升 4.8 个百分点。", encoding="utf-8")
    job.template_file = str(template.relative_to(job.directory))
    job.material_files = [str(source.relative_to(job.directory))]
    job.generation_mode = "local"
    try:
        manager.prepare_for_confirmation(job, template, [str(source)], "local", True)
        assert job.status == "awaiting_confirmation"
        assert job.workflow_state() == "AWAITING_CONFIRMATION"
        plan = trial.SlidePlan.model_validate_json(
            (job.directory / "slide_plan.json").read_bytes()
        )
        assert plan.slides
        edited = trial.apply_plan_edits(plan, trial.ConfirmPlanRequest(
            pages=[trial.PlanPageEdit(page_number=1, include=True)],
            enable_speaker_notes=True,
        ))
        (job.directory / "slide_plan.json").write_text(
            edited.model_dump_json(indent=2), encoding="utf-8"
        )
        manager.resume_after_confirmation(job)
        assert job.status == "completed", job.error
        assert job.workflow_state() == "DONE"
        assert (job.directory / "output.pptx").is_file()
        assert (job.directory / "template.pptx").is_file()
        assert (job.directory / "page-1.png").read_bytes() == b"preview"
        assert not (job.directory / "inputs").exists()
        restored = trial.TrialJobs(tmp_path / "jobs")
        try:
            assert restored.get(job.job_id).status == "completed"
        finally:
            restored.pool.shutdown()
    finally:
        manager.pool.shutdown()
