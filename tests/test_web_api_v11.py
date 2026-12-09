from pathlib import Path
from uuid import uuid4

from fastapi.testclient import TestClient
from pptx import Presentation

from src.models import (
    SlidePagePlan,
    SlidePlan,
    TemplateSchema,
    TemplateSlideSchema,
    TemplateSlot,
    TextFill,
)
from web import app as trial


def _template(path: Path) -> None:
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    shape = slide.shapes.add_textbox(0, 0, 914400, 914400)
    shape.text_frame.text = "模板"
    deck.save(path)


def test_template_upload_builds_health_profile(tmp_path, monkeypatch):
    monkeypatch.setattr(trial, "JOB_ROOT", tmp_path / "jobs")
    monkeypatch.setattr(trial, "TEMPLATE_ROOT", tmp_path / "templates")
    source = tmp_path / "template.pptx"
    _template(source)
    with TestClient(trial.app) as client:
        response = client.post(
            "/api/templates/upload",
            files={
                "template": (
                    source.name,
                    source.read_bytes(),
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
            },
        )
        assert response.status_code == 201, response.text
        payload = response.json()
        assert payload["template_id"]
        assert payload["template"]["score"] >= 0
        items = client.get("/api/templates").json()["templates"]
        assert any(item["id"] == payload["template_id"] for item in items)

        manager = trial.app.state.jobs
        captured = {}

        def fake_schedule(self, job, template, materials, mode, skip_qa):
            captured.update(
                job=job,
                template=Path(template),
                materials=materials,
                mode=mode,
                skip_qa=skip_qa,
            )
            with self.lock:
                self.jobs[job.job_id] = job

        monkeypatch.setattr(type(manager), "schedule_confirmation", fake_schedule)
        response = client.post(
            "/api/jobs",
            data={
                "template_id": payload["template_id"],
                "mode": "local",
                "skip_qa": "true",
                "pause_for_confirmation": "true",
            },
            files={"inputs": ("paper.txt", b"evidence", "text/plain")},
        )
        assert response.status_code == 202, response.text
        assert captured["template"].is_file()
        assert captured["mode"] == "local"
        assert (captured["job"].directory / "template_schema.json").is_file()


def test_sse_emits_snapshot_and_done(tmp_path, monkeypatch):
    monkeypatch.setattr(trial, "JOB_ROOT", tmp_path / "jobs")
    monkeypatch.setattr(trial, "TEMPLATE_ROOT", tmp_path / "templates")
    with TestClient(trial.app) as client:
        manager = trial.app.state.jobs
        job_id = uuid4().hex
        directory = manager.root / job_id
        directory.mkdir(parents=True)
        manager.jobs[job_id] = trial.Job(
            job_id,
            directory,
            status="completed",
            stage="PPTX 已生成",
            page_count=1,
        )
        with client.stream("GET", f"/api/jobs/{job_id}/events") as response:
            text = "".join(response.iter_text())
        assert "event: snapshot" in text
        assert '"status":"completed"' in text
        assert "event: done" in text


def test_static_assets_require_revalidation(tmp_path, monkeypatch):
    monkeypatch.setattr(trial, "JOB_ROOT", tmp_path / "jobs")
    monkeypatch.setattr(trial, "TEMPLATE_ROOT", tmp_path / "templates")
    with TestClient(trial.app) as client:
        response = client.get("/static/app.js")
        assert response.status_code == 200
        assert "no-cache" in response.headers["cache-control"]


def test_optional_auth_cookie_allows_preview_media(tmp_path, monkeypatch):
    monkeypatch.setattr(trial, "JOB_ROOT", tmp_path / "jobs")
    monkeypatch.setattr(trial, "TEMPLATE_ROOT", tmp_path / "templates")
    monkeypatch.setenv("PPT_TRIAL_AUTH_TOKEN", "secret")
    with TestClient(trial.app) as client:
        manager = trial.app.state.jobs
        job_id = uuid4().hex
        directory = manager.root / job_id
        directory.mkdir(parents=True)
        (directory / "page-1.png").write_bytes(b"png")
        manager.jobs[job_id] = trial.Job(
            job_id,
            directory,
            status="completed",
            preview_count=1,
        )
        assert client.get(f"/api/jobs/{job_id}/preview/1").status_code == 401
        client.cookies.set("ppt_trial_auth", "secret")
        response = client.get(f"/api/jobs/{job_id}/preview/1")
        assert response.status_code == 200
        assert response.content == b"png"


def test_job_payload_exposes_quality_state():
    job = trial.Job(
        "a" * 32,
        Path("."),
        status="completed",
        qa_status="failed",
        code_quality={"passed": False, "errors": ["校验失败"]},
    )
    payload = job.payload()
    assert payload["qa_status"] == "failed"
    assert payload["code_quality"]["passed"] is False


def test_confirm_can_edit_title_and_repaint_does_not_drop_content():
    source = TemplateSlideSchema(
        template_slide_index=0,
        layout_type="body",
        semantic_role="正文",
        slots=[
            TemplateSlot(shape_id=1, slot_id="title", slot_type="text", role="slide_title", slot_role="title"),
            TemplateSlot(shape_id=2, slot_id="body_a", slot_type="text", role="body"),
            TemplateSlot(shape_id=3, slot_id="body_b", slot_type="text", role="body"),
        ],
    )
    target = TemplateSlideSchema(
        template_slide_index=1,
        layout_type="two_column",
        semantic_role="双栏",
        slots=[
            TemplateSlot(shape_id=11, slot_id="title", slot_type="text", role="slide_title", slot_role="title"),
            TemplateSlot(shape_id=12, slot_id="left", slot_type="text", role="body"),
            TemplateSlot(shape_id=13, slot_id="right", slot_type="text", role="body"),
        ],
    )
    schema = TemplateSchema(
        template_name="test.pptx",
        template_sha256="a" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[source, target],
    )
    plan = SlidePlan(
        deck_title="测试",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            slot_fills={
                "title": TextFill(paragraphs=["旧标题"]),
                "body_a": TextFill(paragraphs=["第一段"]),
                "body_b": TextFill(paragraphs=["第二段"]),
            },
        )],
    )
    edited = trial.apply_plan_edits(
        plan,
        trial.ConfirmPlanRequest(pages=[
            trial.PlanPageEdit(page_number=1, title="新标题"),
        ]),
        schema,
    )
    assert edited.slides[0].slot_fills["title"].paragraphs == ["新标题"]
    switched = trial.apply_repaint(
        edited,
        schema,
        trial.RepaintRequest(page_number=1, action="switch_layout"),
    )
    assert switched.slides[0].template_slide_index == 1
    assert {fill.paragraphs[0] for fill in switched.slides[0].slot_fills.values()} == {
        "新标题", "第一段", "第二段",
    }


def test_navigation_repair_recomputes_section_index():
    schema = TemplateSchema(
        template_name="test.pptx",
        template_sha256="b" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[
            TemplateSlideSchema(
                template_slide_index=0,
                layout_type="cover",
                semantic_role="封面",
                slots=[],
            ),
            TemplateSlideSchema(
                template_slide_index=1,
                layout_type="body",
                semantic_role="正文",
                slots=[TemplateSlot(shape_id=2, slot_id="body", slot_type="text", role="body")],
            ),
        ],
    )
    plan = SlidePlan(
        deck_title="测试",
        navigation_labels=["背景", "方法", "结果"],
        slides=[
            SlidePagePlan(page_number=1, template_slide_index=0),
            SlidePagePlan(
                page_number=2,
                template_slide_index=1,
                section_idx=2,
                slot_fills={"body": TextFill(paragraphs=["正文"])},
            ),
        ],
    )
    result = trial.apply_repaint(
        plan,
        schema,
        trial.RepaintRequest(page_number=2, action="fix_nav_highlight"),
    )
    assert result.slides[1].section_idx == 0


def test_trim_repaint_shortens_text_without_losing_numbers():
    schema = TemplateSchema(
        template_name="test.pptx",
        template_sha256="c" * 64,
        slide_width_emu=12192000,
        slide_height_emu=6858000,
        slides=[
            TemplateSlideSchema(
                template_slide_index=0,
                layout_type="body",
                semantic_role="正文",
                slots=[TemplateSlot(shape_id=1, slot_id="body", slot_type="text", role="body")],
            ),
        ],
    )
    original = "这是较长的背景说明，用于交代研究动机，准确率为95.2%，后续仍需扩大样本继续验证。"
    plan = SlidePlan(
        deck_title="测试",
        slides=[SlidePagePlan(
            page_number=1,
            template_slide_index=0,
            slot_fills={"body": TextFill(paragraphs=[original])},
        )],
    )
    result = trial.apply_repaint(
        plan,
        schema,
        trial.RepaintRequest(page_number=1, action="trim_text_25pct"),
    )
    trimmed = result.slides[0].slot_fills["body"].paragraphs[0]
    assert len(trimmed) < len(original)
    assert "95.2%" in trimmed


def test_confirm_alias_and_natural_language_regenerate(tmp_path, monkeypatch):
    monkeypatch.setattr(trial, "JOB_ROOT", tmp_path / "jobs")
    monkeypatch.setattr(trial, "TEMPLATE_ROOT", tmp_path / "templates")
    with TestClient(trial.app) as client:
        manager = trial.app.state.jobs
        job_id = uuid4().hex
        directory = manager.root / job_id
        directory.mkdir(parents=True)
        plan = SlidePlan(
            deck_title="测试",
            slides=[SlidePagePlan(page_number=1, template_slide_index=0)],
        )
        (directory / "slide_plan.json").write_text(
            plan.model_dump_json(indent=2),
            encoding="utf-8",
        )
        manager.jobs[job_id] = trial.Job(
            job_id,
            directory,
            status="awaiting_confirmation",
            stage="大纲已就绪",
        )
        monkeypatch.setattr(type(manager), "queue_resume", lambda self, job, message: None)
        response = client.post(
            f"/api/jobs/{job_id}/confirm-outline",
            json={
                "pages": [{"page_number": 1, "include": True}],
                "navigation_labels": ["一", "二", "三", "四", "五", "六"],
                "enable_speaker_notes": True,
            },
        )
        assert response.status_code == 202, response.text

        captured = {}

        def fake_repaint(manager_arg, job_id_arg, page_number, action):
            captured.update(
                manager=manager_arg,
                job_id=job_id_arg,
                page_number=page_number,
                action=action,
            )
            return {"job_id": job_id_arg, "slides": []}

        monkeypatch.setattr(trial, "_apply_repaint_request", fake_repaint)
        response = client.post(
            f"/api/jobs/{job_id}/slides/0/regenerate",
            json={"instruction": "请精简这一页文案"},
        )
        assert response.status_code == 202, response.text
        assert captured["page_number"] == 1
        assert captured["action"] == "trim_text_25pct"
