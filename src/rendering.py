"""Render PowerPoint pages through an isolated LibreOffice profile."""

import json
import os
import shutil
import subprocess
import threading
from pathlib import Path
from tempfile import TemporaryDirectory

from pdf2image import convert_from_path
from pdf2image.exceptions import PDFInfoNotInstalledError, PDFPageCountError, PDFPopplerTimeoutError, PDFSyntaxError


class RenderUnavailable(RuntimeError):
    """The installed renderer could not deliver a complete set of pages."""


_POWERPOINT_LOCK = threading.Lock()


def _powerpoint_executable() -> str | None:
    if os.name != "nt":
        return None
    candidates = [
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files"))
        / "Microsoft Office/root/Office16/POWERPNT.EXE",
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"))
        / "Microsoft Office/root/Office16/POWERPNT.EXE",
    ]
    return next((str(path) for path in candidates if path.is_file()), None)


def _render_with_powerpoint(path: Path, work: Path) -> list[bytes]:
    executable = _powerpoint_executable()
    if not executable:
        raise RenderUnavailable("未检测到 LibreOffice 或 Microsoft PowerPoint")
    output = work / "powerpoint"
    output.mkdir()
    quoted_path = str(path).replace("'", "''")
    quoted_output = str(output).replace("'", "''")
    script = work / "render-powerpoint.ps1"
    script.write_text(
        "$ErrorActionPreference = 'Stop'\n"
        "$ppt = $null\n"
        "$presentation = $null\n"
        "try {\n"
        "  $ppt = New-Object -ComObject PowerPoint.Application\n"
        "  $ppt.Visible = -1\n"
        "  $ppt.DisplayAlerts = 1\n"
        f"  $presentation = $ppt.Presentations.Open('{quoted_path}', $true, $false, $false)\n"
        f"  $presentation.Export('{quoted_output}', 'PNG', 1600, 900)\n"
        "} catch {\n"
        "  Write-Output $_.Exception.Message\n"
        "  throw\n"
        "} finally {\n"
        "  if ($presentation) { $presentation.Close() }\n"
        "  if ($ppt) { $ppt.Quit() }\n"
        "}\n",
        encoding="utf-8-sig",
    )
    with _POWERPOINT_LOCK:
        try:
            completed = subprocess.run(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-NonInteractive",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(script),
                ],
                capture_output=True,
                text=True,
                errors="replace",
                timeout=180,
            )
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise RenderUnavailable(f"PowerPoint 渲染失败：{type(exc).__name__}") from exc
    if completed.returncode:
        details = (completed.stderr or completed.stdout).strip().splitlines()
        hint = f"：{' | '.join(details[-8:])}" if details else ""
        raise RenderUnavailable(f"PowerPoint 导出图片失败{hint}")
    pages = sorted(
        output.glob("*.PNG"),
        key=lambda item: int("".join(character for character in item.stem if character.isdigit()) or 0),
    )
    if not pages:
        raise RenderUnavailable("PowerPoint 未导出任何页面")
    return [page.read_bytes() for page in pages]


def render_slides(pptx_path: Path) -> list[bytes]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        with TemporaryDirectory(prefix="ppt-agent-powerpoint-") as temp:
            return _render_with_powerpoint(Path(pptx_path).resolve(), Path(temp))
    if not shutil.which("pdfinfo") or not shutil.which("pdftoppm"):
        with TemporaryDirectory(prefix="ppt-agent-powerpoint-") as temp:
            return _render_with_powerpoint(Path(pptx_path).resolve(), Path(temp))

    path = Path(pptx_path).resolve()
    with TemporaryDirectory(prefix="ppt-agent-render-") as temp:
        work = Path(temp)
        profile = (work / "profile").as_uri()
        cache = work / "cache"
        cache.mkdir()
        options = json.dumps({"ExportHiddenSlides": {"type": "boolean", "value": "true"}})
        command = [
            soffice, f"-env:UserInstallation={profile}", "--headless", "--convert-to",
            f"pdf:impress_pdf_Export:{options}", "--outdir", str(work), str(path),
        ]
        try:
            completed = subprocess.run(
                command, capture_output=True, text=True, errors="replace",
                timeout=120, env={**os.environ, "XDG_CACHE_HOME": str(cache)},
            )
            pdf_path = work / f"{path.stem}.pdf"
            if completed.returncode or not pdf_path.is_file():
                details = (completed.stderr or completed.stdout).strip().splitlines()
                hint = f"：{details[-1]}" if details else ""
                raise RenderUnavailable(f"LibreOffice 转 PDF 失败{hint}")
            pages = convert_from_path(
                pdf_path, fmt="png", dpi=120, output_folder=work, paths_only=True, timeout=120,
            )
            if not pages:
                raise RenderUnavailable("PDF 未渲染出任何页面")
            return [Path(page).read_bytes() for page in pages]
        except (OSError, subprocess.TimeoutExpired, PDFInfoNotInstalledError,
                PDFPageCountError, PDFPopplerTimeoutError, PDFSyntaxError) as exc:
            raise RenderUnavailable(f"幻灯片渲染失败：{exc}") from exc
