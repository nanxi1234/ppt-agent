"""PDF page extraction with rendered-page OCR for sparse image pages."""

from pathlib import Path

import pymupdf

from ..models import MediaUnderstanding
from ..prompts.media_understanding import SCAN_PROMPT
from .base import BaseIngestor, IngestContext


def _table_assets(page: pymupdf.Page, title: str, ctx: IngestContext) -> list[str]:
    tables = []
    try:
        matches = page.find_tables().tables
        for index, table in enumerate(matches, 1):
            extracted = [
                [value.strip() if value is not None else "" for value in row]
                for row in table.extract()
            ]
            if not extracted:
                continue
            if table.header.external and table.header.names:
                headers = [value.strip() if value else "" for value in table.header.names]
                rows = extracted
            else:
                headers, *rows = extracted
            width = max([len(headers), *(len(row) for row in rows)])
            keep = [
                index for index in range(width)
                if (index < len(headers) and headers[index])
                or any(index < len(row) and row[index] for row in rows)
            ]
            if not keep:
                continue
            headers = [headers[index] if index < len(headers) else "" for index in keep]
            rows = [
                [row[index] if index < len(row) else "" for index in keep]
                for row in rows
            ]
            tables.append(ctx.add_table(f"{title} · 表格 {index}", headers, rows))
    except Exception as exc:
        ctx.warn(f"{title} 表格提取失败（{type(exc).__name__}）")
    return tables


def _understand_scan(page: pymupdf.Page, title: str, ctx: IngestContext) -> MediaUnderstanding | None:
    if not ctx.client.available("vlm"):
        ctx.warn(f"{title} 可能是扫描件，未配置视觉模型")
        return None
    try:
        # Bound the raster size for unusually large PDF page boxes.
        scale = min(150 / 72, 2400 / max(page.rect.width, page.rect.height, 1))
        png = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False).tobytes("png")
        return ctx.client.complete(SCAN_PROMPT, MediaUnderstanding, kind="vlm", image=png)
    except Exception as exc:
        ctx.warn(f"{title} 扫描页识别失败（{type(exc).__name__}）")
        return None


class PdfIngestor(BaseIngestor):
    source_type = "pdf"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        with pymupdf.open(path) as document:
            if document.needs_pass:
                raise ValueError("PDF 已加密，需要密码")
            for index, page in enumerate(document, 1):
                title = f"{path.stem} · 第 {index} 页"
                try:
                    text = page.get_text(sort=True).strip()
                except Exception as exc:
                    ctx.warn(f"{title} 文本提取失败（{type(exc).__name__}）")
                    text = ""
                try:
                    blocks = page.get_text("dict", flags=pymupdf.TEXTFLAGS_DICT)["blocks"]
                    images = [block["image"] for block in blocks if block["type"] == 1 and block.get("image")]
                except Exception as exc:
                    ctx.warn(f"{title} 内嵌图片提取失败（{type(exc).__name__}）")
                    images = []

                understood = None
                if images and sum(character.isalnum() for character in text) < 30:
                    understood = _understand_scan(page, title, ctx)
                    if understood:
                        text = "\n\n".join(dict.fromkeys(filter(None, (text, understood.content_markdown.strip()))))
                image_ids = []
                for data in images:
                    try:
                        image_id = ctx.add_image(
                            data,
                            caption=understood.caption if understood and len(images) == 1 else title,
                            description=understood.vlm_description if understood and len(images) == 1 else "",
                        )
                        if image_id:
                            image_ids.append(image_id)
                    except Exception as exc:
                        ctx.warn(f"{title} 图片保存失败（{type(exc).__name__}）")
                ctx.add_section(
                    title,
                    text,
                    table_ids=_table_assets(page, title, ctx),
                    image_ids=image_ids,
                    page_number=index,
                )
