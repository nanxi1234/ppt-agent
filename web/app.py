"""Owner-only Cloud upload preview for the PPT Agent engine."""

from __future__ import annotations

import asyncio
import hmac
import json
import logging
import math
import os
import re
import shutil
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from contextlib import asynccontextmanager, suppress
from dataclasses import asdict, dataclass, field, replace
from functools import partial
from hashlib import file_digest
from pathlib import Path
from typing import Literal
from urllib.parse import unquote
from uuid import uuid4
from zipfile import BadZipFile, ZipFile

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pptx.exc import PythonPptxError
from pydantic import BaseModel, Field
from starlette.datastructures import UploadFile
from starlette.exceptions import HTTPException as StarletteHTTPException

from core.qc_reflector import run_code_quality_gate
from src.config import Settings
from src.distiller import DocumentDistiller
from src.layout_audit import audit_pptx_layout
from src.ingestors import IngestionRouter
from src.llm_client import ModelClient, ModelError
from src.local_preview import plan_local_preview
from src.models import (
    ImageFill,
    LayoutArchetype,
    RepairAction,
    SlidePagePlan,
    SlidePlan,
    SourceBundle,
    TemplateSchema,
    TemplateSlideSchema,
    TextFill,
    VisualRoute,
)
from src.planner import plan_deck
from src.pptx_builder import build_pptx
from src.rendering import RenderUnavailable, render_slides
from src.template_analyzer import analyze_template
from src.visual_qa import run_visual_qa
from src.visual_pipeline import VisualPipeline, decorate_plan

MAX_FILES = 24
MAX_TOTAL_MB = 96
MAX_BYTES = MAX_TOTAL_MB * 1024**2
RETENTION_SECONDS = max(60, int(os.getenv("PPT_TRIAL_RETENTION_SECONDS", "3600") or "3600"))
MAX_RETAINED_JOBS = max(10, int(os.getenv("PPT_TRIAL_MAX_JOBS", "50") or "50"))
MAX_AWAITING_JOBS = max(5, int(os.getenv("PPT_TRIAL_MAX_AWAITING_JOBS", "20") or "20"))
TEMPLATE_MAX_COUNT = max(10, int(os.getenv("PPT_TEMPLATE_MAX_COUNT", "100") or "100"))
TEMPLATE_MAX_BYTES = max(256 * 1024**2, int(os.getenv("PPT_TEMPLATE_MAX_BYTES", str(2 * 1024**3)) or str(2 * 1024**3)))
STATIC = Path(__file__).with_name("static")
JOB_ROOT = Path(os.getenv("PPT_TRIAL_JOB_DIR") or (STATIC.parents[1] / "work" / "upload-trial-jobs"))
TEMPLATE_ROOT = Path(
    os.getenv("PPT_TEMPLATE_DIR")
    or (JOB_ROOT.parent / "templates")
)
LOGGER = logging.getLogger(__name__)
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


ProgressPhase = Literal[
    "queued", "template", "ingest", "distill", "plan", "confirmation",
    "build", "qa", "render", "completed",
]
WorkflowState = Literal[
    "INGESTING", "DISTILLING", "PLANNING", "AWAITING_CONFIRMATION",
    "BUILDING", "QC_REFLECTING", "DONE", "FAILED",
]


@dataclass(frozen=True)
class JobProgress:
    phase: ProgressPhase = "queued"
    done: int | None = None
    total: int | None = None


class PlanPageEdit(BaseModel):
    page_number: int = Field(ge=1)
    include: bool = True
    title: str | None = Field(default=None, min_length=1, max_length=120)
    layout_archetype: LayoutArchetype | None = None
    visual_route: VisualRoute | None = None


class ConfirmPlanRequest(BaseModel):
    pages: list[PlanPageEdit] = Field(default_factory=list)
    navigation_labels: list[str] = Field(default_factory=list)
    enable_speaker_notes: bool = True


class RepaintRequest(BaseModel):
    page_number: int = Field(ge=1)
    action: RepairAction


class RegenerateSlideRequest(BaseModel):
    instruction: str = Field(min_length=1, max_length=500)


def _is_title_slot(slot) -> bool:
    return slot.role in {"slide_title", "title"} or slot.slot_role == "title"


def _title_slot_id(page: SlidePagePlan, layout: TemplateSlideSchema) -> str | None:
    title_slots = [slot for slot in layout.slots if slot.writable and _is_title_slot(slot)]
    if not title_slots:
        return None
    return next(
        (slot.slot_id for slot in title_slots if slot.slot_id in page.slot_fills),
        title_slots[0].slot_id,
    )


def _has_editable_title(page: SlidePagePlan, schema: TemplateSchema | None) -> bool:
    if schema is None:
        return True
    layout = next(
        (
            slide for slide in schema.slides
            if slide.template_slide_index == page.template_slide_index
        ),
        None,
    )
    return bool(layout and _title_slot_id(page, layout))


def apply_plan_edits(
    plan: SlidePlan,
    request: ConfirmPlanRequest,
    schema: TemplateSchema | None = None,
) -> SlidePlan:
    edits = {edit.page_number: edit for edit in request.pages}
    layouts = (
        {slide.template_slide_index: slide for slide in schema.slides}
        if schema is not None
        else {}
    )
    pages = []
    for page in plan.slides:
        edit = edits.get(page.page_number)
        if edit is not None and not edit.include:
            continue
        updates = {}
        if edit is not None:
            if edit.layout_archetype is not None:
                updates["layout_archetype"] = edit.layout_archetype
            if edit.visual_route is not None:
                updates["visual_route"] = edit.visual_route
            if edit.title is not None:
                title = edit.title.strip()
                if not title:
                    raise ValueError(f"第 {page.page_number} 页标题不能为空")
                layout = layouts.get(page.template_slide_index)
                title_slot_id = _title_slot_id(page, layout) if layout is not None else None
                if title_slot_id is None:
                    raise ValueError(f"第 {page.page_number} 页没有可编辑标题槽位")
                fills = dict(page.slot_fills)
                fills[title_slot_id] = TextFill(paragraphs=[title])
                updates["slot_fills"] = fills
        if not request.enable_speaker_notes:
            updates["speaker_notes"] = ""
        pages.append(page.model_copy(update=updates))
    if not pages:
        raise ValueError("至少需要保留一页演示文稿")
    pages = [page.model_copy(update={"page_number": index}) for index, page in enumerate(pages, 1)]
    labels = [
        label.strip()[:24]
        for label in request.navigation_labels
        if label.strip()
    ][:5]
    return plan.model_copy(update={
        "slides": pages,
        "navigation_labels": labels or plan.navigation_labels,
        "enable_speaker_notes": request.enable_speaker_notes,
    })


def _navigation_section_indexes(
    plan: SlidePlan,
    schema: TemplateSchema,
) -> dict[int, int]:
    """Recompute section positions from the slide order and navigation labels."""
    labels = plan.navigation_labels or [item.label for item in schema.navigation.items]
    if not labels:
        labels = ["研究背景", "核心问题", "方法设计", "实验分析", "结论展望"]
    labels = labels[:5]
    layouts = {slide.template_slide_index: slide for slide in schema.slides}
    content_indexes = [
        index
        for index, page in enumerate(plan.slides)
        if layouts.get(page.template_slide_index) is not None
        and layouts[page.template_slide_index].layout_type not in {"cover", "agenda", "closing"}
    ]
    chunk = max(1, (len(content_indexes) + len(labels) - 1) // len(labels))
    return {
        page_index: min(len(labels) - 1, ordinal // chunk)
        for ordinal, page_index in enumerate(content_indexes)
    }


def _remap_slot_fills(
    page: SlidePagePlan,
    source_layout: TemplateSlideSchema,
    target_layout: TemplateSlideSchema,
) -> dict:
    """Map fills by type and title/body role without silently dropping content."""
    source_slots = {slot.slot_id: slot for slot in source_layout.slots}
    targets = [slot for slot in target_layout.slots if slot.writable]
    used: set[str] = set()
    remapped = {}
    for slot_id, fill in page.slot_fills.items():
        source_slot = source_slots.get(slot_id)
        source_title = _is_title_slot(source_slot) if source_slot is not None else False
        candidates = [
            slot
            for slot in targets
            if slot.slot_id not in used
            and slot.slot_type == fill.type
            and _is_title_slot(slot) == source_title
        ]
        if not candidates:
            raise ValueError(
                f"版式 {target_layout.layout_type} 无法承载当前页的 {fill.type} 内容"
            )
        target = candidates[0]
        remapped[target.slot_id] = fill
        used.add(target.slot_id)
    return remapped


def _trim_text_preserving_numbers(paragraph: str) -> str:
    target = max(1, math.ceil(len(paragraph) * 0.75))
    if len(paragraph) <= target:
        return paragraph
    clauses = re.findall(r".+?(?:[，,；;。！？!?]|$)", paragraph)
    if len(clauses) <= 1:
        return (
            paragraph[:target].rstrip("，,；; ")
            if not re.search(r"\d", paragraph)
            else paragraph
        )
    kept = clauses[:]
    for index in range(len(clauses) - 1, -1, -1):
        if sum(len(item) for item in kept) <= target:
            break
        if re.search(r"\d", clauses[index]):
            continue
        candidate = kept[:index] + kept[index + 1:]
        if candidate and bool(re.search(r"\d", "".join(candidate))) == bool(
            re.search(r"\d", paragraph)
        ):
            kept = candidate
    return "".join(kept).strip()


def apply_repaint(
    plan: SlidePlan,
    schema: TemplateSchema,
    request: RepaintRequest,
) -> SlidePlan:
    try:
        page_index = next(
            index for index, page in enumerate(plan.slides)
            if page.page_number == request.page_number
        )
    except StopIteration as exc:
        raise ValueError("找不到要重绘的页面") from exc
    page = plan.slides[page_index]
    updates: dict = {}
    if request.action == "trim_text_25pct":
        fills = {}
        for slot_id, fill in page.slot_fills.items():
            if isinstance(fill, TextFill):
                paragraphs = [
                    _trim_text_preserving_numbers(paragraph)
                    for paragraph in fill.paragraphs
                ]
                fills[slot_id] = TextFill(paragraphs=paragraphs)
            else:
                fills[slot_id] = fill
        updates["slot_fills"] = fills
    elif request.action == "shrink_font_2pt":
        updates["font_reductions"] = {
            slot_id: page.font_reductions.get(slot_id, 0) + 2
            for slot_id, fill in page.slot_fills.items()
            if isinstance(fill, TextFill)
        }
    elif request.action == "switch_layout":
        layouts = [layout for layout in schema.slides if layout.usable]
        if not layouts:
            raise ValueError("没有可承载当前内容的其它版式")
        source_layout = next(
            (
                layout for layout in layouts
                if layout.template_slide_index == page.template_slide_index
            ),
            None,
        )
        if source_layout is None:
            raise ValueError("当前页模板版式不可用")
        candidates = []
        for layout in layouts:
            try:
                remapped = _remap_slot_fills(page, source_layout, layout)
            except ValueError:
                continue
            candidates.append((layout, remapped))
        if not candidates:
            raise ValueError("没有可承载当前内容且不丢内容的其它版式")
        current = next(
            (index for index, (layout, _) in enumerate(candidates)
             if layout.template_slide_index == page.template_slide_index),
            -1,
        )
        if len(candidates) == 1:
            raise ValueError("没有可承载当前内容的其它版式")
        layout, remapped = candidates[(current + 1) % len(candidates)]
        updates.update({
            "template_slide_index": layout.template_slide_index,
            "layout_archetype": layout.visual_archetype,
            "slot_fills": remapped,
        })
    elif request.action == "regenerate_visual":
        updates["slot_fills"] = {
            slot_id: fill for slot_id, fill in page.slot_fills.items()
            if not isinstance(fill, ImageFill)
        }
        updates["visual_route"] = "ai_concept_illustration"
    elif request.action == "fix_nav_highlight":
        updates["section_idx"] = _navigation_section_indexes(plan, schema).get(
            page_index, page.section_idx
        )
    pages = list(plan.slides)
    pages[page_index] = page.model_copy(update=updates)
    return plan.model_copy(update={"slides": pages})


@dataclass
class Job:
    job_id: str
    directory: Path
    status: Literal["queued", "running", "awaiting_confirmation", "completed", "failed"] = "queued"
    stage: str = "等待处理"
    progress: JobProgress = field(default_factory=JobProgress)
    warnings: list[str] = field(default_factory=list)
    error: str | None = None
    page_count: int | None = None
    preview_count: int = 0
    expires_at: float | None = None
    template_file: str | None = None
    material_files: list[str] = field(default_factory=list)
    generation_mode: Literal["local", "model"] = "local"
    skip_qa: bool = False
    qa_status: Literal["passed", "failed", "skipped"] | None = None
    code_quality: dict | None = None

    def workflow_state(self) -> WorkflowState:
        if self.status == "awaiting_confirmation":
            return "AWAITING_CONFIRMATION"
        if self.status == "completed":
            return "DONE"
        if self.status == "failed":
            return "FAILED"
        phase = self.progress.phase
        if phase in {"queued", "template"}:
            return "INGESTING"
        if phase in {"ingest", "distill"}:
            return "DISTILLING"
        if phase in {"plan", "confirmation"}:
            return "PLANNING"
        if phase == "build":
            return "BUILDING"
        if phase in {"qa", "render"}:
            return "QC_REFLECTING"
        return "INGESTING"

    def payload(self) -> dict:
        base = f"/api/jobs/{self.job_id}"
        return {
            "job_id": self.job_id,
            "status": self.status,
            "workflow_state": self.workflow_state(),
            "stage": self.stage,
            "progress": asdict(self.progress),
            "error": self.error,
            "warnings": self.warnings.copy(),
            "qa_status": self.qa_status,
            "code_quality": self.code_quality,
            "page_count": self.page_count,
            "download_url": f"{base}/download" if self.status == "completed" else None,
            "previews": [f"{base}/preview/{index}" for index in range(1, self.preview_count + 1)],
            "expires_at": self.expires_at,
            "plan_url": f"{base}/plan" if self.status == "awaiting_confirmation" else None,
            "confirm_url": f"{base}/confirm" if self.status == "awaiting_confirmation" else None,
        }


class TrialJobs:
    def __init__(self, root: Path) -> None:
        self.root = root
        self.root.mkdir(mode=0o700, parents=True, exist_ok=True)
        self.pool = ThreadPoolExecutor(max_workers=2, thread_name_prefix="ppt-trial")
        self.lock = threading.Lock()
        self.job_locks: dict[str, threading.RLock] = {}
        self.jobs: dict[str, Job] = {}
        self.restore()

    def save(self, job: Job) -> None:
        data = asdict(job)
        del data["directory"]
        target = job.directory / "job.json"
        temporary = target.with_suffix(".tmp")
        temporary.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        temporary.replace(target)

    def restore(self) -> None:
        for directory in self.root.iterdir():
            if directory.is_symlink() or not directory.is_dir() or not re.fullmatch(r"[0-9a-f]{32}", directory.name):
                continue
            try:
                data = json.loads((directory / "job.json").read_text(encoding="utf-8"))
                if not isinstance(data, dict) or data.pop("job_id") != directory.name:
                    raise ValueError("Stored job ID does not match its directory")
                progress = JobProgress(**data.pop("progress"))
                job = Job(directory.name, directory, progress=progress, **data)
            except (OSError, ValueError, KeyError, TypeError):
                shutil.rmtree(directory, ignore_errors=True)
                continue
            if job.status == "completed" and job.qa_status is None:
                try:
                    qa_data = json.loads((directory / "full_qa.json").read_text(encoding="utf-8"))
                    status = qa_data.get("status")
                    job.qa_status = (
                        status if status in {"passed", "failed", "skipped"} else None
                    )
                    job.code_quality = qa_data.get("code_quality")
                    self.save(job)
                except (OSError, ValueError, TypeError):
                    pass
            if job.status in ("queued", "running"):
                self.fail(job, "生成服务在任务完成前停止。请重新上传文件并生成。", job.warnings)
                shutil.rmtree(directory / "inputs", ignore_errors=True)
            elif job.status == "awaiting_confirmation":
                if job.expires_at is None:
                    job.expires_at = time.time() + RETENTION_SECONDS
                    self.save(job)
                stored_inputs = [
                    path
                    for path in [job.template_file, *job.material_files]
                    if path
                ]
                try:
                    job_root = directory.resolve()
                    inputs_available = bool(stored_inputs) and all(
                        (directory / relative).resolve().is_relative_to(job_root)
                        and (directory / relative).is_file()
                        for relative in stored_inputs
                    )
                except (OSError, ValueError):
                    inputs_available = False
                if not inputs_available:
                    self.fail(
                        job,
                        "等待确认的任务缺少原始模板或资料，请重新上传文件。",
                        job.warnings,
                    )
            else:
                shutil.rmtree(directory / "inputs", ignore_errors=True)
            self.jobs[job.job_id] = job
        self.prune()

    def prune(self) -> None:
        now = time.time()
        with self.lock:
            expired = [
                self.jobs.pop(key) for key, job in list(self.jobs.items())
                if job.expires_at is not None and job.expires_at <= now
            ]
            for job in expired:
                self.job_locks.pop(job.job_id, None)
        for job in expired:
            shutil.rmtree(job.directory, ignore_errors=True)

    def schedule(
        self, job: Job, template: Path, materials: list[str], mode: str, skip_qa: bool,
    ) -> None:
        with self.lock:
            if len(self.jobs) >= MAX_RETAINED_JOBS:
                raise HTTPException(429, "当前保留任务过多，请稍后重试。")
            busy = sum(item.status in ("queued", "running") for item in self.jobs.values())
            if busy >= 6:
                raise HTTPException(429, "已有生成任务在处理，请稍后重试。")
            self.save(job)
            self.jobs[job.job_id] = job
        self.pool.submit(self.run, job, template, materials, mode, skip_qa)

    def schedule_confirmation(
        self,
        job: Job,
        template: Path,
        materials: list[str],
        mode: str,
        skip_qa: bool,
    ) -> None:
        with self.lock:
            if len(self.jobs) >= MAX_RETAINED_JOBS:
                raise HTTPException(429, "当前保留任务过多，请稍后重试。")
            awaiting = sum(item.status == "awaiting_confirmation" for item in self.jobs.values())
            if awaiting >= MAX_AWAITING_JOBS:
                raise HTTPException(429, "等待确认的任务过多，请稍后重试。")
            busy = sum(item.status in ("queued", "running") for item in self.jobs.values())
            if busy >= 6:
                raise HTTPException(429, "已有生成任务在处理，请稍后重试。")
            job.template_file = str(template.relative_to(job.directory))
            job.material_files = [
                str(Path(path).relative_to(job.directory)) for path in materials
            ]
            job.generation_mode = mode
            job.skip_qa = skip_qa
            self.save(job)
            self.jobs[job.job_id] = job
        self.pool.submit(self.prepare_for_confirmation, job, template, materials, mode, skip_qa)

    def queue_resume(self, job: Job, message: str) -> None:
        with self.lock:
            if job.status not in {"awaiting_confirmation", "completed"}:
                raise HTTPException(409, "当前任务状态不能继续生成。")
            busy = sum(item.status in ("queued", "running") for item in self.jobs.values())
            if busy >= 6:
                raise HTTPException(429, "已有生成任务在处理，请稍后重试。")
            job.status = "running"
            job.stage = message
            job.progress = JobProgress("plan")
            job.error = None
            job.qa_status = None
            job.code_quality = None
            job.expires_at = None
            self.save(job)
        self.pool.submit(self.resume_after_confirmation, job)

    def get(self, job_id: str) -> Job:
        job = self.jobs.get(job_id)
        if job is None or (job.expires_at is not None and job.expires_at <= time.time()):
            raise HTTPException(404, "找不到此试用任务，或文件已过期。")
        return job

    def get_job_lock(self, job_id: str) -> threading.RLock:
        with self.lock:
            job = self.jobs.get(job_id)
            if job is None or (job.expires_at is not None and job.expires_at <= time.time()):
                raise HTTPException(404, "找不到此试用任务，或文件已过期。")
            return self.job_locks.setdefault(job_id, threading.RLock())

    def _job_lock(self, job_id: str) -> threading.RLock:
        with self.lock:
            return self.job_locks.setdefault(job_id, threading.RLock())

    def stage(
        self, job: Job, phase: ProgressPhase, message: str,
        done: int | None = None, total: int | None = None,
    ) -> None:
        with self.lock:
            job.status = "running"
            job.stage = message
            job.progress = JobProgress(phase, done, total)
            job.expires_at = None

    def prepare_for_confirmation(
        self,
        job: Job,
        template: Path,
        materials: list[str],
        mode: str,
        skip_qa: bool,
    ) -> None:
        warnings: list[str] = []
        try:
            settings = Settings.from_env()
            local = mode == "local"
            if local:
                settings = replace(settings, **{
                    kind: replace(getattr(settings, kind), api_key="")
                    for kind in ("llm", "vlm", "stt")
                })
            client = ModelClient(settings)
            self.stage(job, "template", "解析模板并生成严格槽位档案")
            schema = analyze_template(
                template,
                job.directory / "template_schema.json",
                no_vlm=local,
                client=client,
                progress=partial(self.stage, job, "template"),
            )
            bundle = IngestionRouter(client).ingest(
                materials,
                job.directory / "assets",
                progress=partial(self.stage, job, "ingest"),
            )
            warnings.extend(bundle.warnings)
            self.stage(job, "distill", "执行条件提炼与视觉路由")
            distiller = DocumentDistiller()
            if distiller.should_distill(bundle):
                distiller.write(bundle, job.directory / "distilled_document.json")
            self.stage(job, "plan", "规划大纲并等待人工确认", 0, max(1, len(bundle.sections)))
            if local:
                plan = plan_local_preview(schema, bundle)
            else:
                plan = plan_deck(
                    schema,
                    bundle,
                    client=client,
                    warnings=warnings,
                    progress=partial(self.stage, job, "plan"),
                    editorial_review=True,
                )
            plan = decorate_plan(plan, schema, bundle)
            warnings.extend(warning for warning in bundle.warnings if warning not in warnings)
            (job.directory / "source_bundle.json").write_text(
                bundle.model_dump_json(indent=2), encoding="utf-8"
            )
            (job.directory / "slide_plan.json").write_text(
                plan.model_dump_json(indent=2), encoding="utf-8"
            )
            with self.lock:
                job.status = "awaiting_confirmation"
                job.stage = "大纲已就绪，请确认页面与视觉路线"
                job.progress = JobProgress("confirmation")
                job.page_count = len(plan.slides)
                job.warnings = warnings
                job.error = None
                job.expires_at = time.time() + RETENTION_SECONDS
                job.skip_qa = skip_qa
                self.save(job)
        except (BadZipFile, PythonPptxError):
            self.fail(job, "模板无法读取，请上传 PowerPoint 可正常打开的 .pptx 文件。", warnings)
            shutil.rmtree(job.directory / "inputs", ignore_errors=True)
        except (ModelError, ValueError) as exc:
            self.fail(job, str(exc), warnings)
            shutil.rmtree(job.directory / "inputs", ignore_errors=True)
        except Exception as exc:
            LOGGER.exception("PPT confirmation preparation failed")
            self.fail(
                job,
                f"规划过程中遇到无法处理的文件或版式（{type(exc).__name__}: {str(exc)[:160]}）。",
                warnings,
            )
            shutil.rmtree(job.directory / "inputs", ignore_errors=True)

    def run(self, job: Job, template: Path, materials: list[str], mode: str, skip_qa: bool) -> None:
        workspace = template.parent.parent
        warnings = []
        output = job.directory / "output.pptx"
        qa_status = None
        code_quality = None
        try:
            settings = Settings.from_env()
            local = mode == "local"
            if local:
                settings = replace(settings, **{
                    kind: replace(getattr(settings, kind), api_key="") for kind in ("llm", "vlm", "stt")
                })
            client = ModelClient(settings)
            self.stage(job, "template", "读取模板页面和可编辑槽位")
            schema = analyze_template(
                template, workspace / "schema.json", no_vlm=local, client=client,
                progress=partial(self.stage, job, "template"),
            )
            bundle = IngestionRouter(client).ingest(
                materials, workspace / "assets", progress=partial(self.stage, job, "ingest"),
            )
            warnings.extend(
                warning.replace(str(workspace) + "/", "").replace("materials/", "")
                for warning in bundle.warnings
            )
            self.stage(job, "plan", "规划页面并填充原生槽位")
            if local:
                plan = plan_local_preview(schema, bundle)
                warnings.extend(warning for warning in bundle.warnings if warning not in warnings)
                plan = VisualPipeline(job.directory).prepare(
                    schema, bundle, plan, allow_remote_visuals=False
                )
                self.stage(job, "build", "构建可编辑的 PowerPoint")
                build_pptx(template, schema, bundle, plan, output)
                layout_issues = audit_pptx_layout(output, schema)
                warnings.extend(issue.detail for issue in layout_issues)
                gate = run_code_quality_gate(output, schema, plan)
                code_quality = gate.model_dump(mode="json")
                qa_status = "skipped" if gate.passed else "failed"
                warnings.extend(f"代码硬门禁：{error}" for error in gate.errors)
            else:
                plan = plan_deck(
                    schema, bundle, client=client, warnings=warnings,
                    progress=partial(self.stage, job, "plan"),
                    editorial_review=True,
                )
                warnings.extend(warning for warning in bundle.warnings if warning not in warnings)
                plan = VisualPipeline(job.directory).prepare(schema, bundle, plan)
                self.stage(job, "build", "构建可编辑的 PowerPoint")
                result = run_visual_qa(
                    template, schema, bundle, plan, output, client=client,
                    skip=skip_qa or not client.available("vlm"),
                    progress=partial(self.stage, job, "qa"),
                )
                plan = result.plan
                qa_status = result.status
                code_quality = result.code_quality
                warnings.extend(result.warnings)
                qa_payload = {
                    "status": result.status,
                    "rounds": result.rounds,
                    "plan": result.plan.model_dump(mode="json"),
                    "reports": [report.model_dump(mode="json") for report in result.reports],
                    "warnings": list(result.warnings),
                    "font_reductions": [
                        {"page_number": page, "slot_id": slot_id, "points": points}
                        for (page, slot_id), points in sorted(result.font_reductions.items())
                    ],
                    "removed_images": [
                        {"page_number": page, "slot_id": slot_id}
                        for page, slot_id in sorted(result.removed_images)
                    ],
                    "layout_issues": [asdict(issue) for issue in result.layout_issues],
                    "code_quality": result.code_quality,
                }
                (job.directory / "full_qa.json").write_text(
                    json.dumps(qa_payload, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            distiller = DocumentDistiller()
            if distiller.should_distill(bundle):
                distiller.write(bundle, job.directory / "distilled_document.json")
            (job.directory / "template_schema.json").write_text(
                schema.model_dump_json(indent=2), encoding="utf-8",
            )
            (job.directory / "source_bundle.json").write_text(
                bundle.model_dump_json(indent=2), encoding="utf-8",
            )
            (job.directory / "slide_plan.json").write_text(
                plan.model_dump_json(indent=2), encoding="utf-8",
            )
            self.stage(job, "render", "渲染幻灯片预览", 0, len(plan.slides))
            preview_count = 0
            try:
                pages = render_slides(output)
                if len(pages) == len(plan.slides):
                    for index, page in enumerate(pages, start=1):
                        (job.directory / f"page-{index}.png").write_bytes(page)
                        self.stage(job, "render", "保存逐页预览", index, len(pages))
                    preview_count = len(pages)
                else:
                    warnings.append("截图页数与输出不一致，仍可下载 PPTX。")
            except (RenderUnavailable, OSError) as exc:
                LOGGER.info("Optional slideshow preview unavailable: %s", type(exc).__name__)
                warnings.append("当前无法显示幻灯片截图，仍可下载 PPTX。")
            with self.lock:
                job.page_count = len(plan.slides)
                job.preview_count = preview_count
                job.warnings = warnings
                job.status = "completed"
                job.stage = (
                    "PPTX 已生成，仍有代码或视觉质检问题"
                    if qa_status == "failed"
                    else "PPTX 已生成（视觉质检未执行）"
                    if qa_status == "skipped"
                    else "PPTX 已生成"
                )
                job.progress = JobProgress("completed")
                job.qa_status = qa_status
                job.code_quality = code_quality
                job.expires_at = time.time() + RETENTION_SECONDS
                self.save(job)
        except (BadZipFile, PythonPptxError):
            self.fail(job, "模板无法读取，请上传 PowerPoint 可正常打开的 .pptx 文件。", warnings)
        except (ModelError, ValueError) as exc:
            self.fail(job, str(exc), warnings)
        except Exception as exc:
            LOGGER.exception("PPT upload job failed")
            self.fail(
                job,
                f"生成过程中遇到无法处理的文件或版式（{type(exc).__name__}: {str(exc)[:160]}）。",
                warnings,
            )
        finally:
            shutil.rmtree(workspace, ignore_errors=True)

    def resume_after_confirmation(self, job: Job) -> None:
        with self._job_lock(job.job_id):
            self._resume_after_confirmation(job)

    def _resume_after_confirmation(self, job: Job) -> None:
        warnings = list(job.warnings)
        output = job.directory / "output.pptx"
        qa_status = None
        code_quality = None
        try:
            template = job.directory / (job.template_file or "inputs/template/template.pptx")
            if not template.is_file():
                raise ValueError("确认后的模板文件已不可用，请重新提交任务")
            kept_template = job.directory / "template.pptx"
            if template.resolve() != kept_template.resolve():
                shutil.copyfile(template, kept_template)
            schema = TemplateSchema.model_validate_json(
                (job.directory / "template_schema.json").read_bytes()
            )
            bundle = SourceBundle.model_validate_json(
                (job.directory / "source_bundle.json").read_bytes()
            )
            plan = SlidePlan.model_validate_json(
                (job.directory / "slide_plan.json").read_bytes()
            )
            settings = Settings.from_env()
            local = job.generation_mode == "local"
            if local:
                settings = replace(settings, **{
                    kind: replace(getattr(settings, kind), api_key="")
                    for kind in ("llm", "vlm", "stt")
                })
            client = ModelClient(settings)
            self.stage(job, "plan", "应用大纲确认与快捷重绘")
            plan = VisualPipeline(job.directory).prepare(
                schema,
                bundle,
                plan,
                allow_remote_visuals=not local,
            )
            (job.directory / "source_bundle.json").write_text(
                bundle.model_dump_json(indent=2), encoding="utf-8"
            )
            (job.directory / "slide_plan.json").write_text(
                plan.model_dump_json(indent=2), encoding="utf-8"
            )
            self.stage(job, "build", "构建可编辑的 PowerPoint")
            if local:
                build_pptx(kept_template, schema, bundle, plan, output)
                layout_issues = audit_pptx_layout(output, schema)
                warnings.extend(issue.detail for issue in layout_issues)
                gate = run_code_quality_gate(output, schema, plan)
                code_quality = gate.model_dump(mode="json")
                qa_status = "skipped" if gate.passed else "failed"
                warnings.extend(f"代码硬门禁：{error}" for error in gate.errors)
            else:
                result = run_visual_qa(
                    kept_template,
                    schema,
                    bundle,
                    plan,
                    output,
                    client=client,
                    skip=job.skip_qa or not client.available("vlm"),
                    progress=partial(self.stage, job, "qa"),
                )
                plan = result.plan
                qa_status = result.status
                code_quality = result.code_quality
                warnings.extend(result.warnings)
                (job.directory / "full_qa.json").write_text(
                    json.dumps({
                        "status": result.status,
                        "rounds": result.rounds,
                        "plan": result.plan.model_dump(mode="json"),
                        "reports": [report.model_dump(mode="json") for report in result.reports],
                        "warnings": list(result.warnings),
                        "code_quality": result.code_quality,
                    }, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            (job.directory / "slide_plan.json").write_text(
                plan.model_dump_json(indent=2), encoding="utf-8"
            )
            self.stage(job, "render", "渲染幻灯片预览", 0, len(plan.slides))
            preview_count = 0
            try:
                pages = render_slides(output)
                if len(pages) == len(plan.slides):
                    for index, page in enumerate(pages, start=1):
                        (job.directory / f"page-{index}.png").write_bytes(page)
                        self.stage(job, "render", "保存逐页预览", index, len(pages))
                    preview_count = len(pages)
            except (RenderUnavailable, OSError):
                warnings.append("当前无法显示幻灯片截图，仍可下载 PPTX。")
            with self.lock:
                job.page_count = len(plan.slides)
                job.preview_count = preview_count
                job.warnings = warnings
                job.status = "completed"
                job.stage = (
                    "PPTX 已生成，仍有代码或视觉质检问题"
                    if qa_status == "failed"
                    else "PPTX 已生成（视觉质检未执行）"
                    if qa_status == "skipped"
                    else "PPTX 已生成"
                )
                job.progress = JobProgress("completed")
                job.qa_status = qa_status
                job.code_quality = code_quality
                job.template_file = "template.pptx"
                job.material_files = []
                job.expires_at = time.time() + RETENTION_SECONDS
                self.save(job)
        except (BadZipFile, PythonPptxError):
            self.fail(job, "模板无法读取，请重新上传有效的 .pptx 文件。", warnings)
        except (ModelError, ValueError) as exc:
            self.fail(job, str(exc), warnings)
        except Exception as exc:
            LOGGER.exception("PPT confirmed job failed")
            self.fail(
                job,
                f"生成过程中遇到无法处理的文件或版式（{type(exc).__name__}: {str(exc)[:160]}）。",
                warnings,
            )
        finally:
            shutil.rmtree(job.directory / "inputs", ignore_errors=True)

    def fail(self, job: Job, message: str, warnings: list[str]) -> None:
        with self.lock:
            job.warnings = warnings
            job.error = message
            job.status = "failed"
            job.stage = "生成未完成"
            job.expires_at = time.time() + RETENTION_SECONDS
            self.save(job)
        (job.directory / "output.pptx").unlink(missing_ok=True)


def prune_templates(root: Path | None = None) -> None:
    """Bound reusable template profiles by count and total bytes."""
    root = root or TEMPLATE_ROOT
    if not root.is_dir():
        return
    candidates = []
    for directory in root.iterdir():
        if directory.is_symlink() or not directory.is_dir():
            continue
        if not re.fullmatch(r"[0-9a-f]{12}", directory.name):
            continue
        files = [directory / "template.pptx", directory / "template_profile.json"]
        existing = [path for path in files if path.is_file()]
        if not existing:
            continue
        try:
            size = sum(path.stat().st_size for path in existing)
            modified = directory.stat().st_mtime
        except OSError:
            continue
        candidates.append((modified, size, directory))
    ordered = sorted(candidates, key=lambda item: item[0], reverse=True)
    retained = ordered[:TEMPLATE_MAX_COUNT]
    for _mtime, _size, directory in ordered[TEMPLATE_MAX_COUNT:]:
        shutil.rmtree(directory, ignore_errors=True)
    total = sum(item[1] for item in retained)
    while total > TEMPLATE_MAX_BYTES and retained:
        _mtime, size, directory = retained.pop()
        shutil.rmtree(directory, ignore_errors=True)
        total -= size


@asynccontextmanager
async def lifespan(app: FastAPI):
    manager = await asyncio.to_thread(TrialJobs, JOB_ROOT)
    app.state.jobs = manager
    app.state.template_upload_lock = asyncio.Lock()

    async def expire_jobs() -> None:
        while True:
            await asyncio.sleep(60)
            await asyncio.to_thread(manager.prune)
            await asyncio.to_thread(prune_templates)

    sweep = asyncio.create_task(expire_jobs())
    try:
        yield
    finally:
        sweep.cancel()
        with suppress(asyncio.CancelledError):
            await sweep
        await asyncio.to_thread(
            manager.pool.shutdown,
            wait=False,
            cancel_futures=True,
        )


app = FastAPI(title="PPT Agent 文件试用", docs_url=None, redoc_url=None, openapi_url=None, lifespan=lifespan)
app.mount("/static", StaticFiles(directory=STATIC), name="static")


def _check_optional_auth(request: Request) -> JSONResponse | None:
    expected = os.getenv("PPT_TRIAL_AUTH_TOKEN", "").strip()
    if not expected or not request.url.path.startswith("/api/"):
        return None
    auth_header = request.headers.get("authorization", "")
    token = (
        auth_header[7:].strip()
        if auth_header.lower().startswith("bearer ")
        else request.headers.get("x-api-token", "").strip()
    )
    token = token or unquote(request.cookies.get("ppt_trial_auth", "")).strip()
    if not token or not hmac.compare_digest(token, expected):
        return JSONResponse({"detail": "需要有效的访问令牌。"}, status_code=401)
    return None


@app.middleware("http")
async def preview_boundaries(request: Request, call_next):
    auth_error = _check_optional_auth(request)
    if auth_error is not None:
        return auth_error
    if request.method == "POST":
        if request.headers.get("sec-fetch-site") == "cross-site":
            return JSONResponse({"detail": "请从试用页面提交文件。"}, status_code=403)
        origin = request.headers.get("origin")
        allowed_origin = os.getenv("PPT_TRIAL_ORIGIN", "").rstrip("/")
        if origin and origin not in (str(request.base_url).rstrip("/"), allowed_origin):
            return JSONResponse({"detail": "请从试用页面提交文件。"}, status_code=403)
        size = request.headers.get("content-length")
        if size:
            try:
                valid = 0 < int(size) <= MAX_BYTES + 1024**2
            except ValueError:
                valid = False
            if not valid:
                return JSONResponse({"detail": f"上传总量上限为 {MAX_TOTAL_MB} MiB。"}, status_code=413)
    response = await call_next(request)
    if request.url.path.startswith("/api/"):
        response.headers["Cache-Control"] = "no-store"
    elif request.url.path.startswith("/static/"):
        response.headers["Cache-Control"] = "no-cache, max-age=0, must-revalidate"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "same-origin"
    return response


@app.get("/")
async def index():
    return FileResponse(STATIC / "index.html", headers={"Cache-Control": "no-cache"})


@app.get("/healthz")
async def healthz(request: Request):
    if not hasattr(request.app.state, "jobs"):
        return JSONResponse({"status": "starting"}, status_code=503)
    return {
        "status": "ok",
        "service": "ppt-agent",
        "version": "1.0.0",
    }


@app.get("/api/config")
async def upload_config():
    model_label = None
    vlm_available = False
    try:
        client = ModelClient()
        if client.available("llm"):
            endpoint = client.settings.llm
            model_label = f"DeepSeek · {endpoint.model}" if endpoint.is_deepseek else endpoint.model
            vlm_available = client.available("vlm")
    except ValueError:
        pass
    return {
        "model_available": model_label is not None, "model_label": model_label,
        "vlm_available": vlm_available, "max_files": MAX_FILES, "max_total_mb": MAX_TOTAL_MB,
        "workflow_states": [
            "INGESTING", "DISTILLING", "PLANNING", "AWAITING_CONFIRMATION",
            "BUILDING", "QC_REFLECTING", "DONE",
        ],
    }


def _template_payload(schema: TemplateSchema) -> dict:
    cleaning = schema.cleaning
    health = schema.health_report
    return {
        "id": schema.template_sha256[:12],
        "name": schema.template_name,
        "grade": health.grade,
        "score": health.score,
        "warnings": health.warnings,
        "slide_count": len(schema.slides),
        "usable_slide_count": health.usable_slide_count,
        "available_layouts": health.available_layouts,
        "ad_slides_removed": len(cleaning.vendor_ad_slides),
        "genre_slides_skipped": len(cleaning.genre_skipped_slides),
        "stock_photos_to_replace": cleaning.replaceable_stock_photo_count,
        "navigation_items": len(schema.navigation.items),
        "closing_slide_found": cleaning.closing_slide_index is not None,
        "profile_version": schema.profile_version,
    }


@app.get("/api/templates")
async def template_health(request: Request):
    manager: TrialJobs = request.app.state.jobs
    items = {}
    with manager.lock:
        jobs = list(manager.jobs.values())
    for job in jobs:
        schema_path = job.directory / "template_schema.json"
        if not schema_path.is_file():
            continue
        try:
            schema = TemplateSchema.model_validate_json(schema_path.read_bytes())
        except (OSError, ValueError):
            continue
        if schema.template_sha256 in items:
            continue
        items[schema.template_sha256] = _template_payload(schema)
    if TEMPLATE_ROOT.is_dir():
        for profile_path in TEMPLATE_ROOT.glob("*/template_profile.json"):
            try:
                schema = TemplateSchema.model_validate_json(profile_path.read_bytes())
            except (OSError, ValueError):
                continue
            items.setdefault(schema.template_sha256, _template_payload(schema))
    return {"templates": list(items.values())}


def _stored_template(template_id: str) -> tuple[Path, TemplateSchema]:
    if not re.fullmatch(r"[0-9a-f]{12}", template_id):
        raise HTTPException(400, "模板 ID 格式无效。")
    directory = TEMPLATE_ROOT / template_id
    template = directory / "template.pptx"
    profile = directory / "template_profile.json"
    if not template.is_file() or not profile.is_file():
        raise HTTPException(404, "找不到此模板档案。")
    try:
        schema = TemplateSchema.model_validate_json(profile.read_bytes())
    except (OSError, ValueError) as exc:
        raise HTTPException(500, "模板档案已损坏。") from exc
    return template, schema


@app.post("/api/templates/upload", status_code=201)
async def upload_template(request: Request):
    try:
        form = await request.form(max_files=1, max_fields=3, max_part_size=4 * 1024)
    except StarletteHTTPException as exc:
        raise HTTPException(exc.status_code, "无法读取模板上传。") from exc
    try:
        upload = form.get("template")
        if not isinstance(upload, UploadFile) or not _filename(upload).lower().endswith(".pptx"):
            raise HTTPException(400, "请选择一份有效的 .pptx 模板。")
        staging = TEMPLATE_ROOT / f".{uuid4().hex}"
        await asyncio.to_thread(staging.mkdir, parents=True, exist_ok=False)
        target = staging / "template.pptx"
        try:
            remaining = await _copy_upload(upload, target, MAX_BYTES)
            if remaining == MAX_BYTES:
                raise HTTPException(400, "模板文件为空。")
            _check_template(target)
            with target.open("rb") as handle:
                digest = await asyncio.to_thread(file_digest, handle, "sha256")
            async with request.app.state.template_upload_lock:
                template_id = digest.hexdigest()[:12]
                final = TEMPLATE_ROOT / template_id
                profile = final / "template_profile.json"
                schema = None
                if profile.is_file():
                    try:
                        schema = TemplateSchema.model_validate_json(profile.read_bytes())
                    except (OSError, ValueError):
                        shutil.rmtree(final, ignore_errors=True)
                if schema is None:
                    if final.exists():
                        shutil.rmtree(final, ignore_errors=True)
                    await asyncio.to_thread(staging.replace, final)
                    target = final / "template.pptx"
                    profile = final / "template_profile.json"
                    schema = await asyncio.to_thread(
                        analyze_template,
                        target,
                        profile,
                        no_vlm=True,
                    )
            return {
                "template_id": schema.template_sha256[:12],
                "template": _template_payload(schema),
            }
        finally:
            if staging.exists():
                shutil.rmtree(staging, ignore_errors=True)
    finally:
        await form.close()


def _filename(upload: UploadFile) -> str:
    basename = (upload.filename or "").replace("\\", "/").rsplit("/", 1)[-1]
    basename = re.sub(r"[\x00-\x1f\x7f]", "", basename).strip().lstrip(".")
    if not basename:
        raise HTTPException(400, "上传的文件缺少名称。")
    if len(basename.encode("utf-8")) > 240:
        raise HTTPException(400, "上传文件名过长，请缩短名称后重试。")
    return basename


async def _copy_upload(upload: UploadFile, target: Path, remaining: int) -> int:
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("wb") as destination:
        while data := await upload.read(1024 * 1024):
            remaining -= len(data)
            if remaining < 0:
                raise HTTPException(413, f"上传总量上限为 {MAX_TOTAL_MB} MiB。")
            await asyncio.to_thread(destination.write, data)
    return remaining


def _check_template(path: Path) -> None:
    try:
        with ZipFile(path) as archive:
            archive.getinfo("ppt/presentation.xml")
    except (BadZipFile, KeyError) as exc:
        raise HTTPException(400, "模板无法读取，请选用有效的 .pptx 文件。") from exc


@app.post("/api/jobs", status_code=202)
async def create_job(request: Request):
    manager: TrialJobs = request.app.state.jobs
    try:
        form = await request.form(max_files=MAX_FILES + 1, max_fields=8, max_part_size=4096)
    except StarletteHTTPException as exc:
        raise HTTPException(exc.status_code, f"无法读取上传。单次可提交 1 份模板与最多 {MAX_FILES} 份资料。") from exc
    try:
        template = form.get("template")
        template_id = str(form.get("template_id", "") or "").strip()
        uploads = form.getlist("inputs")
        mode = form.get("mode", "local")
        skip_qa = form.get("skip_qa", "false") == "true"
        pause_for_confirmation = form.get("pause_for_confirmation", "false") == "true"
        if mode not in ("local", "model"):
            raise HTTPException(400, "请选择支持的生成方式。")
        if mode == "model" and not (await upload_config())["model_available"]:
            raise HTTPException(400, "当前未配置文本模型，可先使用本地模板填充。")
        stored_template = None
        if template_id:
            stored_template, stored_schema = _stored_template(template_id)
        elif not isinstance(template, UploadFile) or not _filename(template).lower().endswith(".pptx"):
            raise HTTPException(400, "请上传 .pptx 模板或提供有效的 template_id。")
        if not 1 <= len(uploads) <= MAX_FILES or any(not isinstance(item, UploadFile) for item in uploads):
            raise HTTPException(400, f"请添加 1 至 {MAX_FILES} 份资料。")

        job_id = uuid4().hex
        directory = manager.root / job_id
        workspace = directory / "inputs"
        try:
            if stored_template is not None:
                template_path = workspace / "template" / (stored_schema.template_name or "template.pptx")
                template_path.parent.mkdir(parents=True, exist_ok=True)
                template_size = stored_template.stat().st_size
                if template_size <= 0 or template_size > MAX_BYTES:
                    raise HTTPException(413, f"上传总量上限为 {MAX_TOTAL_MB} MiB。")
                await asyncio.to_thread(shutil.copyfile, stored_template, template_path)
                await asyncio.to_thread(
                    shutil.copyfile,
                    stored_template.parent / "template_profile.json",
                    directory / "template_schema.json",
                )
                remaining = MAX_BYTES - template_size
            else:
                template_path = workspace / "template" / _filename(template)
                remaining = await _copy_upload(template, template_path, MAX_BYTES)
            await asyncio.to_thread(_check_template, template_path)
            paths = []
            for number, upload in enumerate(uploads, start=1):
                target = workspace / "materials" / str(number) / _filename(upload)
                remaining = await _copy_upload(upload, target, remaining)
                paths.append(str(target))
            job = Job(job_id, directory)
            if pause_for_confirmation:
                manager.schedule_confirmation(job, template_path, paths, mode, skip_qa)
            else:
                manager.schedule(job, template_path, paths, mode, skip_qa)
        except BaseException:
            shutil.rmtree(directory, ignore_errors=True)
            raise
    finally:
        await form.close()
    with manager.lock:
        return job.payload()


@app.get("/api/jobs/{job_id}")
async def job_status(job_id: str, request: Request):
    manager: TrialJobs = request.app.state.jobs
    with manager.lock:
        return manager.get(job_id).payload()


@app.get("/api/jobs/{job_id}/events")
async def job_events(job_id: str, request: Request):
    manager: TrialJobs = request.app.state.jobs
    with manager.lock:
        manager.get(job_id)

    async def event_stream():
        previous = None
        heartbeat_at = time.monotonic()
        while True:
            if await request.is_disconnected():
                break
            with manager.lock:
                try:
                    payload = manager.get(job_id).payload()
                except HTTPException:
                    yield 'event: error\ndata: {"detail":"任务已过期或不存在"}\n\n'
                    break
            signature = (
                payload["status"],
                payload["workflow_state"],
                payload["stage"],
                payload["progress"],
            )
            if signature != previous:
                previous = signature
                heartbeat_at = time.monotonic()
                data = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
                yield f"event: snapshot\ndata: {data}\n\n"
            elif time.monotonic() - heartbeat_at >= 15:
                heartbeat_at = time.monotonic()
                yield ": heartbeat\n\n"
            if payload["status"] in {"completed", "failed"}:
                yield "event: done\ndata: {}\n\n"
                break
            await asyncio.sleep(0.75)

    return StreamingResponse(
        event_stream(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "X-Accel-Buffering": "no",
            "Connection": "keep-alive",
        },
    )


def _page_title(page: SlidePagePlan, schema: TemplateSchema | None = None) -> str:
    if schema is not None:
        layout = next(
            (slide for slide in schema.slides if slide.template_slide_index == page.template_slide_index),
            None,
        )
        if layout is not None:
            title_ids = {
                slot.slot_id for slot in layout.slots
                if _is_title_slot(slot)
            }
            title = next(
                (
                    " ".join(fill.paragraphs)
                    for slot_id, fill in page.slot_fills.items()
                    if slot_id in title_ids and isinstance(fill, TextFill) and fill.paragraphs
                ),
                "",
            )
            if title:
                return title[:80]
    return next(
        (
            " ".join(fill.paragraphs)
            for fill in page.slot_fills.values()
            if isinstance(fill, TextFill) and fill.paragraphs
        ),
        page.rationale or f"第 {page.page_number} 页",
    )[:80]


def _plan_payload(job: Job, plan: SlidePlan) -> dict:
    try:
        schema = TemplateSchema.model_validate_json(
            (job.directory / "template_schema.json").read_bytes()
        )
    except (OSError, ValueError):
        schema = None
    return {
        "job_id": job.job_id,
        "status": job.status,
        "workflow_state": job.workflow_state(),
        "deck_title": plan.deck_title,
        "navigation_labels": plan.navigation_labels,
        "enable_speaker_notes": plan.enable_speaker_notes,
        "slides": [
            {
                "page_number": page.page_number,
                "title": _page_title(page, schema),
                "title_editable": _has_editable_title(page, schema),
                "template_slide_index": page.template_slide_index,
                "layout_archetype": page.layout_archetype,
                "visual_route": page.visual_route,
                "diagram_spec": page.diagram_spec.model_dump(mode="json") if page.diagram_spec else None,
                "section_idx": page.section_idx,
                "speaker_notes": page.speaker_notes,
            }
            for page in plan.slides
        ],
    }


@app.get("/api/jobs/{job_id}/plan")
async def job_plan(job_id: str, request: Request):
    manager: TrialJobs = request.app.state.jobs
    with manager.lock:
        job = manager.get(job_id)
    if job.status not in {"awaiting_confirmation", "completed"}:
        raise HTTPException(409, "大纲尚未准备完成。")
    try:
        plan = SlidePlan.model_validate_json(
            (job.directory / "slide_plan.json").read_bytes()
        )
    except (OSError, ValueError) as exc:
        raise HTTPException(404, "找不到可用的大纲。") from exc
    return _plan_payload(job, plan)


@app.post("/api/jobs/{job_id}/confirm", status_code=202)
@app.post("/api/jobs/{job_id}/confirm-outline", status_code=202)
async def confirm_job(job_id: str, body: ConfirmPlanRequest, request: Request):
    manager: TrialJobs = request.app.state.jobs
    with manager.get_job_lock(job_id):
        with manager.lock:
            job = manager.get(job_id)
            if job.status != "awaiting_confirmation":
                raise HTTPException(409, "当前任务不在大纲确认阶段。")
        try:
            schema = None
            if any(edit.title is not None for edit in body.pages):
                schema = TemplateSchema.model_validate_json(
                    (job.directory / "template_schema.json").read_bytes()
                )
            plan = SlidePlan.model_validate_json(
                (job.directory / "slide_plan.json").read_bytes()
            )
            plan = apply_plan_edits(plan, body, schema)
            (job.directory / "slide_plan.json").write_text(
                plan.model_dump_json(indent=2), encoding="utf-8"
            )
        except (OSError, ValueError) as exc:
            raise HTTPException(400, str(exc)) from exc
        manager.queue_resume(job, "已确认大纲，开始生成与质检")
        return _plan_payload(job, plan)


def _apply_repaint_request(
    manager: TrialJobs,
    job_id: str,
    page_number: int,
    action: RepairAction,
) -> dict:
    with manager.get_job_lock(job_id):
        with manager.lock:
            job = manager.get(job_id)
            if job.status not in {"awaiting_confirmation", "completed"}:
                raise HTTPException(409, "页面正在生成或质检，请完成后再重绘。")
        try:
            schema = TemplateSchema.model_validate_json(
                (job.directory / "template_schema.json").read_bytes()
            )
            plan = SlidePlan.model_validate_json(
                (job.directory / "slide_plan.json").read_bytes()
            )
            body = RepaintRequest(page_number=page_number, action=action)
            plan = apply_repaint(plan, schema, body)
            (job.directory / "slide_plan.json").write_text(
                plan.model_dump_json(indent=2), encoding="utf-8"
            )
        except (OSError, ValueError) as exc:
            raise HTTPException(400, str(exc)) from exc
        if job.status == "completed":
            manager.queue_resume(job, f"正在执行第 {page_number} 页快捷重绘")
        return _plan_payload(job, plan)


@app.post("/api/jobs/{job_id}/repaint", status_code=202)
async def repaint_page(job_id: str, body: RepaintRequest, request: Request):
    return _apply_repaint_request(
        request.app.state.jobs,
        job_id,
        body.page_number,
        body.action,
    )


@app.post("/api/jobs/{job_id}/slides/{slide_idx}/regenerate", status_code=202)
async def regenerate_slide(
    job_id: str,
    slide_idx: int,
    body: RegenerateSlideRequest,
    request: Request,
):
    if slide_idx < 0:
        raise HTTPException(400, "幻灯片序号必须从 0 开始。")
    instruction = body.instruction.strip()
    action: RepairAction
    if re.search(r"精简|缩短|压缩|变短", instruction):
        action = "trim_text_25pct"
    elif re.search(r"字号|缩小|字体", instruction):
        action = "shrink_font_2pt"
    elif re.search(r"换图|图表|视觉|图片", instruction):
        action = "regenerate_visual"
    elif re.search(r"版式|布局", instruction):
        action = "switch_layout"
    elif re.search(r"导航|高亮", instruction):
        action = "fix_nav_highlight"
    else:
        raise HTTPException(
            422,
            "暂不支持此修改。可尝试：精简文案、缩小字号、换图、更换版式或修复导航。",
        )
    return _apply_repaint_request(
        request.app.state.jobs,
        job_id,
        slide_idx + 1,
        action,
    )


@app.get("/api/jobs/{job_id}/download")
async def download(job_id: str, request: Request):
    manager: TrialJobs = request.app.state.jobs
    with manager.lock:
        job = manager.get(job_id)
        if job.status != "completed":
            raise HTTPException(409, "PPTX 还未生成。")
        output = job.directory / "output.pptx"
    return FileResponse(output, filename="PPT-Agent-生成稿.pptx", media_type=PPTX_MIME)


@app.get("/api/jobs/{job_id}/preview/{page}")
async def preview(job_id: str, page: int, request: Request):
    manager: TrialJobs = request.app.state.jobs
    with manager.lock:
        job = manager.get(job_id)
        if job.status != "completed" or not 1 <= page <= job.preview_count:
            raise HTTPException(404, "没有此页的截图。")
        screenshot = job.directory / f"page-{page}.png"
    return FileResponse(screenshot, media_type="image/png")
