from pathlib import Path
from uuid import uuid4

from fastapi.testclient import TestClient
from pptx import Presentation

from src.models import SlidePagePlan, SlidePlan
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
