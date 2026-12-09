"""Command-line entry points for template-driven PPTX generation."""

import json
import logging
from collections import Counter
from hashlib import file_digest
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Annotated, NoReturn
from zipfile import BadZipFile

import typer
from lxml.etree import XMLSyntaxError
from pptx.exc import PythonPptxError
from rich.console import Console
from rich.logging import RichHandler
from rich.panel import Panel
from rich.table import Table
from rich.text import Text

from .ingestors import IngestionRouter
from .distiller import DocumentDistiller
from .llm_client import ModelClient, ModelError
from .models import ImageFill, SourceBundle, TableFill, TemplateSchema
from dataclasses import asdict
from .evidence import extract_evidence_index
from .planner import plan_deck
from .template_analyzer import analyze_template
from .visual_qa import QAResult, run_visual_qa
from .visual_pipeline import VisualPipeline

app = typer.Typer(help="用原始模板和多类型资料生成可编辑的 PPTX。", no_args_is_help=True)
console = Console()
errors = Console(stderr=True)
_COMMAND_ERRORS = (OSError, ValueError, ModelError, PythonPptxError, XMLSyntaxError, BadZipFile)

TemplateOption = Annotated[
    Path, typer.Option("--template", exists=True, dir_okay=False, readable=True, help="原始 PowerPoint 模板。"),
]
InputsOption = Annotated[
    list[str], typer.Option("--input", help="输入文件、目录、ZIP 或网页 URL。可重复使用。"),
]
OutputOption = Annotated[Path, typer.Option("--out", dir_okay=False, help="输出文件路径。")]
WorkDirOption = Annotated[Path, typer.Option("--work-dir", file_okay=False, help="中间 JSON 与图片资产目录。")]
RoundsOption = Annotated[int | None, typer.Option("--max-qa-rounds", min=0, help="每页允许的最大视觉修复轮数。")]
SkipOption = Annotated[bool, typer.Option("--skip-qa", help="跳过生成稿渲染和视觉质检。")]
NoVisionOption = Annotated[bool, typer.Option("--no-vlm", help="模板分析仅使用规则。")]


@app.callback()
def configure_logging() -> None:
    logging.basicConfig(
        level=logging.WARNING,
        format="%(message)s",
        handlers=[RichHandler(console=errors, show_time=False, show_path=False, show_level=False)],
    )
    logging.getLogger("src.visual_qa").setLevel(logging.INFO)


def _abort(exc: Exception) -> NoReturn:
    errors.print(Panel(Text(f"执行失败：{exc}"), border_style="red"))
    raise typer.Exit(1) from None


def _show(title: str, stats: dict[str, object]) -> None:
    table = Table.grid(padding=(0, 2))
    for key, value in stats.items():
        table.add_row(Text(key, style="bold"), Text(str(value)))
    console.print(Panel(table, title=title, border_style="cyan", expand=False))


def _show_warnings(warnings: list[str]) -> None:
    if warnings:
        console.print(Panel(Text("\n".join(f"• {warning}" for warning in warnings)), title="告警", border_style="yellow"))


def _distinct(*paths: Path) -> None:
    resolved = [path.resolve() for path in paths]
    if len(set(resolved)) != len(resolved):
        raise ValueError("输入文件、输出文件与中间产物必须使用不同路径")


def _pptx_suffix(path: Path) -> None:
    if path.suffix.lower() != ".pptx":
        raise ValueError(f"需要 .pptx 文件路径：{path}")


def _write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=path.parent, mode="w", encoding="utf-8", delete=False) as stream:
        temporary = Path(stream.name)
        try:
            json.dump(payload, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
            stream.close()
            temporary.replace(path)
        finally:
            temporary.unlink(missing_ok=True)


def _analyze(template: Path, out: Path, force: bool, no_vlm: bool, client: ModelClient) -> TemplateSchema:
    _pptx_suffix(template)
    with console.status("分析模板形状和样式…"):
        schema = analyze_template(template, out, force=force, no_vlm=no_vlm, client=client)
    _show("模板分析完成", {
        "模板页数": len(schema.slides),
        "可用样板页": sum(slide.usable for slide in schema.slides),
        "动态槽位数": sum(len(slide.slots) for slide in schema.slides),
        "模板索引": out,
    })
    return schema


def _ingest(inputs: list[str], work_dir: Path, out: Path, client: ModelClient) -> SourceBundle:
    with console.status("摄取资料、抽取内容和资产…"):
        bundle = IngestionRouter(client).ingest(inputs, work_dir / "assets")
        _write_json(out, bundle.model_dump(mode="json"))
    statuses = Counter(source.status for source in bundle.sources)
    _show("资料摄取完成", {
        "输入来源": len(bundle.sources),
        "成功 / 部分成功": f"{statuses['success']} / {statuses['partial']}",
        "章节 / 表格 / 图片": f"{len(bundle.sections)} / {len(bundle.tables)} / {len(bundle.images)}",
        "告警数": len(bundle.warnings),
        "资料包": out,
    })
    _show_warnings(bundle.warnings)
    return bundle


def _qa_payload(result: QAResult) -> dict:
    return {
        "status": result.status,
        "rounds": result.rounds,
        "warnings": result.warnings,
        "reports": [report.model_dump(mode="json") for report in result.reports],
        "font_reductions": [
            {"page_number": number, "slot_id": slot_id, "points": points}
            for (number, slot_id), points in sorted(result.font_reductions.items())
        ],
        "removed_images": [
            {"page_number": number, "slot_id": slot_id}
            for number, slot_id in sorted(result.removed_images)
        ],
        "layout_issues": [issue.to_dict() for issue in result.layout_issues],
        "code_quality": result.code_quality,
    }


def _generate(
    template: Path,
    schema: TemplateSchema,
    bundle: SourceBundle,
    out: Path,
    work_dir: Path,
    max_qa_rounds: int | None,
    skip_qa: bool,
    client: ModelClient,
) -> None:
    _pptx_suffix(template)
    _pptx_suffix(out)
    plan_path = work_dir / "slide_plan.json"
    qa_path = work_dir / "qa_report.json"
    _distinct(template, out, plan_path, qa_path)
    with template.open("rb") as stream:
        if file_digest(stream, "sha256").hexdigest() != schema.template_sha256:
            raise ValueError("模板文件与模板索引的 SHA256 不一致，请重新执行 analyze")
    if not client.available("llm"):
        raise ModelError("生成文稿需要在 .env 中配置 LLM_API_KEY、LLM_BASE_URL 和 LLM_MODEL")

    planning_warnings: list[str] = []
    with console.status("规划大纲、拆页并填充槽位…"):
        plan = plan_deck(
            schema,
            bundle,
            client=client,
            warnings=planning_warnings,
            editorial_review=True,
        )
        distiller = DocumentDistiller()
        if distiller.should_distill(bundle):
            distilled = distiller.write(bundle, work_dir / "distilled_document.json")
            planning_warnings.append(
                f"条件提炼完成：{len(distilled.core_sections)} 个章节，"
                f"{len(distilled.key_metrics)} 条逐字指标。"
            )
        plan = VisualPipeline(work_dir).prepare(schema, bundle, plan)
        _write_json(work_dir / "source_bundle.json", bundle.model_dump(mode="json"))
        _write_json(plan_path, plan.model_dump(mode="json"))
    with console.status("构建原生 PPTX…" if skip_qa else "构建原生 PPTX 并进行视觉质检…"):
        result = run_visual_qa(
            template, schema, bundle, plan, out, client=client, max_qa_rounds=max_qa_rounds, skip=skip_qa,
        )
        _write_json(plan_path, result.plan.model_dump(mode="json"))
        _write_json(qa_path, _qa_payload(result))
        evidence_entries = [asdict(entry) for entry in extract_evidence_index(bundle)]
        if evidence_entries:
            _write_json(work_dir / "evidence_index.json", {"entries": evidence_entries})

    fills = [fill for slide in result.plan.slides for fill in slide.slot_fills.values()]
    qa_status = {"passed": "通过", "failed": "有待处理问题，已保留最佳版本", "skipped": "已跳过"}[result.status]
    _show("PPTX 已生成", {
        "生成页数": len(result.plan.slides),
        "复用图片（去重）": len({fill.image_id for fill in fills if isinstance(fill, ImageFill)}),
        "填充原生表格": sum(bool(fill.headers or fill.rows) for fill in fills if isinstance(fill, TableFill)),
        "资料告警 / 规划告警 / 质检告警": f"{len(bundle.warnings)} / {len(planning_warnings)} / {len(result.warnings)}",
        "质检状态": qa_status,
        "质检修复轮次": result.rounds,
        "生成文件": out,
        "页面计划": plan_path,
        "质检报告": qa_path,
    })
    _show_warnings(planning_warnings + result.warnings)


@app.command()
def analyze(
    template: TemplateOption,
    out: OutputOption,
    force: Annotated[bool, typer.Option("--force", "--force-analyze", help="忽略同哈希缓存。")] = False,
    no_vlm: NoVisionOption = False,
) -> None:
    """分析模板并保存语义索引。"""
    try:
        _analyze(template, out, force, no_vlm, ModelClient())
    except _COMMAND_ERRORS as exc:
        _abort(exc)


@app.command()
def ingest(
    inputs: InputsOption,
    out: OutputOption,
    work_dir: WorkDirOption = Path("work"),
) -> None:
    """抽取混合资料，保存统一资料包和图片资产。"""
    try:
        local_files = [Path(item).expanduser().resolve() for item in inputs if not item.lower().startswith(("https://", "http://"))]
        if out.resolve() in local_files:
            raise ValueError("资料包输出路径与某个输入相同")
        _ingest(inputs, work_dir, out, ModelClient())
    except _COMMAND_ERRORS as exc:
        _abort(exc)


@app.command()
def generate(
    template: TemplateOption,
    schema: Annotated[Path, typer.Option("--schema", exists=True, dir_okay=False, readable=True, help="模板索引 JSON。")],
    bundle: Annotated[Path, typer.Option("--bundle", exists=True, dir_okay=False, readable=True, help="资料包 JSON。")],
    out: OutputOption,
    max_qa_rounds: RoundsOption = None,
    skip_qa: SkipOption = False,
) -> None:
    """从已有模板索引和资料包生成并质检 PPTX。"""
    try:
        _distinct(template, schema, bundle, out, out.parent / "slide_plan.json", out.parent / "qa_report.json")
        template_schema = TemplateSchema.model_validate_json(schema.read_bytes())
        source_bundle = SourceBundle.model_validate_json(bundle.read_bytes())
        _show_warnings(source_bundle.warnings)
        _generate(template, template_schema, source_bundle, out, out.parent, max_qa_rounds, skip_qa, ModelClient())
    except _COMMAND_ERRORS as exc:
        _abort(exc)


@app.command()
def run(
    template: TemplateOption,
    inputs: InputsOption,
    out: OutputOption,
    work_dir: WorkDirOption = Path("work"),
    max_qa_rounds: RoundsOption = None,
    skip_qa: SkipOption = False,
    force_analyze: Annotated[bool, typer.Option("--force-analyze", help="强制刷新模板索引。")] = False,
    no_vlm: NoVisionOption = False,
) -> None:
    """依次分析模板、摄取资料、生成并质检 PPTX。"""
    try:
        _pptx_suffix(out)
        schema_path = work_dir / "template_schema.json"
        bundle_path = work_dir / "source_bundle.json"
        _distinct(template, out, schema_path, bundle_path, work_dir / "slide_plan.json", work_dir / "qa_report.json")
        local_files = {
            Path(item).expanduser().resolve() for item in inputs
            if not item.lower().startswith(("https://", "http://"))
        }
        if any(path.resolve() in local_files for path in (
            out, schema_path, bundle_path, work_dir / "slide_plan.json", work_dir / "qa_report.json",
        )):
            raise ValueError("输出路径与某个输入相同")
        client = ModelClient()
        schema = _analyze(template, schema_path, force_analyze, no_vlm, client)
        bundle = _ingest(inputs, work_dir, bundle_path, client)
        _generate(template, schema, bundle, out, work_dir, max_qa_rounds, skip_qa, client)
    except _COMMAND_ERRORS as exc:
        _abort(exc)


if __name__ == "__main__":
    app()
