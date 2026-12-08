import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches
from typer.testing import CliRunner

from src import main
from src.config import ModelEndpoint, Settings
from src.models import Outline, OutlinePage, SlidePagePlan, TextFill

runner = CliRunner()


class FixtureModel:
    def __init__(self):
        endpoint = ModelEndpoint("test", "https://example.com/v1", "fixture")
        self.settings = Settings(endpoint, endpoint, endpoint)

    def available(self, kind):
        return kind == "llm"

    def complete(self, prompt, response_model, **_):
        data = json.loads(prompt.rsplit("\n\n", 1)[-1])
        if response_model is Outline:
            return Outline(deck_title="示例简报", slides=[
                OutlinePage(title="可编辑文字", template_slide_index=0, section_ids=["sec_001"], estimated_chars=10),
            ])
        assert response_model is SlidePagePlan
        return SlidePagePlan(
            page_number=data["page_number"], template_slide_index=data["template_slide_index"],
            slot_fills={data["slots"][0]["slot_id"]: TextFill(paragraphs=["原生正文内容已成功更新并保存"])},
        )


def _fixture(tmp_path: Path) -> tuple[Path, Path]:
    template = tmp_path / "fixture.pptx"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(7), Inches(2))
    box.text_frame.paragraphs[0].add_run().text = "请在此替换为最新业务资料并保留文本格式。"
    deck.save(template)
    inputs = tmp_path / "source.md"
    inputs.write_text("# 业务报告\n\n原生正文内容已成功更新并保存", encoding="utf-8")
    return template, inputs


@pytest.mark.parametrize("command", [None, "analyze", "ingest", "generate", "run"])
def test_help(command):
    args = [command, "--help"] if command else ["--help"]
    result = runner.invoke(main.app, args)
    assert result.exit_code == 0, result.output
    assert "Usage" in result.output
    if command != "ingest" and command:
        assert "--template" in result.output


def test_separate_commands_and_one_click_pipeline(tmp_path, monkeypatch):
    monkeypatch.setattr(main, "ModelClient", FixtureModel)
    template, source = _fixture(tmp_path)
    work = tmp_path / "work"
    schema = work / "template_schema.json"
    bundle = work / "source_bundle.json"
    out = work / "separate.pptx"
    separate = [
        ["analyze", "--template", str(template), "--out", str(schema), "--force", "--no-vlm"],
        ["ingest", "--input", str(source), "--work-dir", str(work), "--out", str(bundle)],
        ["generate", "--template", str(template), "--schema", str(schema), "--bundle", str(bundle),
         "--out", str(out), "--skip-qa", "--max-qa-rounds", "0"],
    ]
    for args in separate:
        invocation = runner.invoke(main.app, args)
        assert invocation.exit_code == 0, invocation.output or repr(invocation.exception)
    assert Presentation(out).slides[0].shapes[0].text_frame.text == "原生正文内容已成功更新并保存"
    assert json.loads((work / "qa_report.json").read_text())["status"] == "skipped"

    different_work = tmp_path / "run-work"
    different_out = tmp_path / "deliverable" / "run.pptx"
    run = runner.invoke(main.app, [
        "run", "--template", str(template), "--input", str(source),
        "--input", str(tmp_path / "missing.pdf"), "--out", str(different_out),
        "--work-dir", str(different_work), "--skip-qa", "--no-vlm", "--force-analyze",
    ])
    assert run.exit_code == 0, run.output or repr(run.exception)
    for name in ["template_schema.json", "source_bundle.json", "slide_plan.json", "qa_report.json"]:
        assert (different_work / name).is_file()
    assert json.loads((different_work / "source_bundle.json").read_text())["warnings"]
    assert Presentation(different_out).slides[0].shapes[0].text_frame.text == "原生正文内容已成功更新并保存"


def test_analyze_reports_broken_template_and_prevents_overwrite(tmp_path, monkeypatch):
    monkeypatch.setattr(main, "ModelClient", FixtureModel)
    broken = tmp_path / "broken.pptx"
    broken.write_text("corrupted", encoding="utf-8")
    result = runner.invoke(main.app, [
        "analyze", "--template", str(broken), "--out", str(tmp_path / "schema.json"), "--no-vlm",
    ])
    assert result.exit_code == 1
    assert "执行失败" in result.output
    same_file = runner.invoke(main.app, [
        "analyze", "--template", str(broken), "--out", str(broken), "--no-vlm",
    ])
    assert same_file.exit_code == 1
    assert broken.read_text() == "corrupted"
