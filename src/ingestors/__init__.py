"""Dispatch files, URLs, directories, and ZIP members to individual parsers."""

import stat
from collections.abc import Callable
from shutil import copyfile
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import BadZipFile, ZipFile

from ..llm_client import ModelClient
from ..models import ImageAsset, SourceBundle, SourceRecord
from .base import BaseIngestor, IngestContext
from .docx_ingestor import DocxIngestor
from .image_ingestor import ImageIngestor
from .media_ingestor import MediaIngestor
from .pdf_ingestor import PdfIngestor
from .pptx_ingestor import PptxIngestor
from .table_ingestor import TableIngestor
from .text_ingestor import TEXT_SUFFIXES, TextIngestor, looks_like_text
from .web_ingestor import WebIngestor

_ZIP_SIGNATURES = (b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")
_IMAGE_SIGNATURES = (b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff", b"GIF87a", b"GIF89a", b"BM")
_AUDIO_SUFFIXES = (".mp3", ".wav", ".m4a")
_VIDEO_SUFFIXES = (".mp4", ".mov", ".webm")
_MAX_ARCHIVE_DEPTH = 8
_MAX_ARCHIVE_FILES = 10_000
_MAX_EXPANDED_BYTES = 1024**3


def _hidden(part: str) -> bool:
    return part.startswith(".") or part == "__MACOSX"


@dataclass
class _Job:
    assets_dir: Path
    bundle: SourceBundle
    images_by_md5: dict[str, ImageAsset] = field(default_factory=dict)
    archive_files: int = 0
    expanded_bytes: int = 0


class IngestionRouter:
    def __init__(self, client: ModelClient | None = None) -> None:
        self.client = client or ModelClient()
        self.text = TextIngestor()
        self.pdf = PdfIngestor()
        self.docx = DocxIngestor()
        self.pptx = PptxIngestor()
        self.table = TableIngestor()
        self.image = ImageIngestor()
        self.media = MediaIngestor()
        self.web = WebIngestor()
        self.by_extension = {
            **dict.fromkeys(TEXT_SUFFIXES, self.text),
            **dict.fromkeys((".xlsx", ".xls", ".csv"), self.table),
            **dict.fromkeys((".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff"), self.image),
            **dict.fromkeys(_AUDIO_SUFFIXES + _VIDEO_SUFFIXES, self.media),
            ".pdf": self.pdf, ".docx": self.docx, ".pptx": self.pptx,
        }

    def ingest(
        self, inputs: list[str], assets_dir: Path, *,
        progress: Callable[[str, int | None, int | None], None] | None = None,
    ) -> SourceBundle:
        job = _Job(Path(assets_dir).resolve(), SourceBundle(bundle_id=f"job_{uuid4().hex}"))
        total = len(inputs)
        if progress and total:
            progress("解析上传资料", 0, total)
        for completed, value in enumerate(inputs, start=1):
            if value.lower().startswith(("https://", "http://")):
                self._parse(self.web, value, value, job)
            else:
                self._walk(Path(value).expanduser(), value, job, depth=0, explicit=True)
            if progress:
                progress("解析上传资料", completed, total)
        for record in job.bundle.sources:
            source_sections = [
                section for section in job.bundle.sections
                if section.source_id == record.source_id
            ]
            record.char_count = sum(len(section.content_markdown) for section in source_sections)
            pages = {section.page_number for section in source_sections if section.page_number is not None}
            record.page_count = len(pages) or (1 if source_sections else record.page_count)
        return job.bundle

    def _record(self, origin: str, source_type: str, job: _Job) -> SourceRecord:
        record = SourceRecord(source_id=f"src_{len(job.bundle.sources) + 1}", origin=origin, source_type=source_type)
        job.bundle.sources.append(record)
        return record

    def _failure(self, origin: str, message: str, job: _Job, *, skipped: bool = False, source_type: str = "unknown") -> None:
        record = self._record(origin, source_type, job)
        record.status = "skipped" if skipped else "failed"
        job.bundle.warnings.append(f"{origin}：{message}")

    def _parse(self, parser: BaseIngestor, source: Path | str, origin: str, job: _Job) -> None:
        source_type = parser.source_type
        if parser is self.media:
            source_type = "video" if Path(source).suffix.lower() in _VIDEO_SUFFIXES else "audio"
        record = self._record(origin, source_type, job)
        context = IngestContext(job.bundle, record, job.assets_dir, self.client, job.images_by_md5)
        before = (len(job.bundle.sections), len(job.bundle.tables), len(job.bundle.images))
        try:
            parser.ingest(source, context)
        except Exception as exc:
            context.warn(f"解析失败（{type(exc).__name__}）: {exc}")
            after = (len(job.bundle.sections), len(job.bundle.tables), len(job.bundle.images))
            record.status = "partial" if before != after else "failed"

    def _walk(self, path: Path, origin: str, job: _Job, depth: int, *, explicit: bool = False) -> None:
        try:
            if not explicit and (path.is_symlink() or _hidden(path.name) or path.absolute() == job.assets_dir):
                return
            if path.is_dir():
                for child in sorted(path.iterdir()):
                    self._walk(child, str(child), job, depth)
                return
            if not path.is_file():
                self._failure(origin, "路径不存在或不是普通文件", job)
                return
            with path.open("rb") as stream:
                prefix = stream.read(4096)
            parser = self.by_extension.get(path.suffix.lower())
            if path.suffix.lower() == ".zip" or (parser is None and prefix.startswith(_ZIP_SIGNATURES)):
                packaged = self._inspect_zip(path)
                if packaged is None:
                    self._archive(path, origin, job, depth)
                else:
                    parser, extension = packaged
                    with TemporaryDirectory(prefix="ppt-agent-office-") as temporary:
                        typed = Path(temporary) / path.with_suffix(extension).name
                        copyfile(path, typed)
                        self._parse(parser, typed, origin, job)
                return
            elif parser is None:
                parser = self._sniff(prefix)
            if parser is None:
                self._failure(origin, "已跳过不支持的二进制文件", job, skipped=True)
            else:
                self._parse(parser, path, origin, job)
        except (OSError, BadZipFile, RecursionError) as exc:
            self._failure(origin, f"读取失败（{type(exc).__name__}）: {exc}", job)

    def _inspect_zip(self, path: Path) -> tuple[BaseIngestor, str] | None:
        if path.suffix.lower() == ".zip":
            return None
        with ZipFile(path) as archive:
            members = set(archive.namelist())
        if "[Content_Types].xml" in members:
            for member, parser, extension in (
                ("word/document.xml", self.docx, ".docx"),
                ("ppt/presentation.xml", self.pptx, ".pptx"),
                ("xl/workbook.xml", self.table, ".xlsx"),
            ):
                if member in members:
                    return parser, extension
        return None

    def _sniff(self, prefix: bytes) -> BaseIngestor | None:
        if prefix.startswith(b"%PDF-"):
            return self.pdf
        if prefix.startswith(_IMAGE_SIGNATURES) or (
            prefix.startswith(b"RIFF") and prefix[8:12] == b"WEBP"
        ):
            return self.image
        if looks_like_text(prefix):
            return self.text
        return None

    def _archive(self, path: Path, origin: str, job: _Job, depth: int) -> None:
        if depth >= _MAX_ARCHIVE_DEPTH:
            self._failure(origin, "ZIP 嵌套深度超过限制", job, skipped=True, source_type="archive")
            return
        try:
            with ZipFile(path) as archive, TemporaryDirectory(prefix="ppt-agent-zip-") as temporary:
                for info in archive.infolist():
                    if info.is_dir():
                        continue
                    normalized = info.filename.replace("\\", "/")
                    member = PurePosixPath(normalized)
                    member_origin = f"{origin}!/{normalized}"
                    if (not member.parts or member.is_absolute() or ".." in member.parts or ":" in member.parts[0]
                        or stat.S_ISLNK(info.external_attr >> 16)):
                        self._failure(member_origin, "已跳过不安全的 ZIP 条目", job, skipped=True, source_type="archive")
                        continue
                    if any(_hidden(part) for part in member.parts):
                        continue
                    job.archive_files += 1
                    if job.archive_files > _MAX_ARCHIVE_FILES:
                        self._failure(origin, "ZIP 条目数超过限制", job, skipped=True, source_type="archive")
                        break
                    if job.expanded_bytes + info.file_size > _MAX_EXPANDED_BYTES:
                        self._failure(member_origin, "ZIP 解包大小超过限制", job, skipped=True, source_type="archive")
                        continue
                    try:
                        entry_dir = Path(temporary) / str(job.archive_files)
                        entry_dir.mkdir()
                        destination = entry_dir / member.name
                        with archive.open(info) as source, destination.open("wb") as target:
                            while chunk := source.read(1024 * 1024):
                                job.expanded_bytes += len(chunk)
                                if job.expanded_bytes > _MAX_EXPANDED_BYTES:
                                    raise ValueError("ZIP 解包大小超过限制")
                                target.write(chunk)
                        self._walk(destination, member_origin, job, depth + 1)
                        destination.unlink(missing_ok=True)
                        entry_dir.rmdir()
                    except (BadZipFile, RuntimeError, OSError, ValueError, NotImplementedError) as exc:
                        self._failure(member_origin, f"ZIP 条目读取失败: {exc}", job, source_type="archive")
        except (BadZipFile, OSError) as exc:
            self._failure(origin, f"损坏或无法读取的 ZIP: {exc}", job, source_type="archive")
