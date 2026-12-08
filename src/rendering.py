"""Render PowerPoint pages through an isolated LibreOffice profile."""

import json
import os
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory

from pdf2image import convert_from_path
from pdf2image.exceptions import PDFInfoNotInstalledError, PDFPageCountError, PDFPopplerTimeoutError, PDFSyntaxError


class RenderUnavailable(RuntimeError):
    """The installed renderer could not deliver a complete set of pages."""


def render_slides(pptx_path: Path) -> list[bytes]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RenderUnavailable("未检测到 LibreOffice（soffice）")
    if not shutil.which("pdfinfo") or not shutil.which("pdftoppm"):
        raise RenderUnavailable("未检测到 Poppler（pdfinfo / pdftoppm）")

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
