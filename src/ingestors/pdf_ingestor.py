"""PDF page extraction with rendered-page OCR for sparse image pages."""

from pathlib import Path
import re

import pymupdf

from ..models import MediaUnderstanding
from ..prompts.media_understanding import SCAN_PROMPT
from .base import BaseIngestor, IngestContext

_FIGURE_CAPTION = re.compile(r"^\s*(?:图|figure|fig\.?)\s*\d+", re.I)


def _nearby_graphic(a: pymupdf.Rect, b: pymupdf.Rect, page_rect: pymupdf.Rect) -> bool:
    gap_x = max(6, page_rect.width * 0.04)
    gap_y = max(6, page_rect.height * 0.04)
    return not (
        a.x1 < b.x0 - gap_x
        or b.x1 < a.x0 - gap_x
        or a.y1 < b.y0 - gap_y
        or b.y1 < a.y0 - gap_y
    )


def _figure_cluster(
    candidates: list[pymupdf.Rect],
    page_rect: pymupdf.Rect,
) -> list[pymupdf.Rect]:
    """Keep only the nearest connected set of vector graphics."""
    remaining = list(candidates)
    cluster = [remaining.pop(0)]
    changed = True
    while changed:
        changed = False
        for rect in list(remaining):
            if any(_nearby_graphic(rect, member, page_rect) for member in cluster):
                cluster.append(rect)
                remaining.remove(rect)
                changed = True
    return cluster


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


def _caption_figure_assets(
    page: pymupdf.Page,
    title: str,
    ctx: IngestContext,
) -> list[str]:
    """Crop vector figures using a nearby Figure N caption as the anchor."""
    try:
        blocks = page.get_text("blocks")
        graphics = [
            pymupdf.Rect(item["rect"])
            for item in page.get_drawings()
            if item.get("rect") is not None
        ]
    except Exception as exc:
        ctx.warn(f"{title} 图注区域提取失败（{type(exc).__name__}）")
        return []
    if not graphics:
        return []
    page_rect = page.rect
    page_area = max(1, page_rect.width * page_rect.height)
    graphics = [
        rect for rect in graphics
        if rect.width * rect.height >= page_area * 0.0005
        and rect.width * rect.height <= page_area * 0.75
    ]
    image_ids = []
    for block in blocks:
        if len(block) < 7 or block[6] != 0:
            continue
        caption = re.sub(r"\s+", " ", str(block[4])).strip()
        if not _FIGURE_CAPTION.match(caption):
            continue
        caption_rect = pymupdf.Rect(block[:4])
        candidates = [
            rect for rect in graphics
            if rect.y1 <= caption_rect.y0 + 6
            and caption_rect.y0 - rect.y0 <= page_rect.height * 0.55
            and min(rect.x1, caption_rect.x1) > max(rect.x0, caption_rect.x0)
        ]
        if not candidates:
            continue
        candidates.sort(key=lambda rect: (caption_rect.y0 - rect.y1, -rect.width * rect.height))
        clip = pymupdf.Rect(candidates[0])
        for rect in _figure_cluster(candidates, page_rect)[1:]:
            clip |= rect
        pad_x = max(8, page_rect.width * 0.015)
        pad_y = max(8, page_rect.height * 0.015)
        clip = pymupdf.Rect(
            max(page_rect.x0, clip.x0 - pad_x),
            max(page_rect.y0, clip.y0 - pad_y),
            min(page_rect.x1, clip.x1 + pad_x),
            min(caption_rect.y1 + pad_y, clip.y1 + pad_y),
        )
        if clip.width < 80 or clip.height < 50:
            continue
        scale = min(3.0, 2400 / max(clip.width, clip.height, 1))
        try:
            png = page.get_pixmap(
                matrix=pymupdf.Matrix(scale, scale),
                clip=clip,
                alpha=False,
            ).tobytes("png")
            image_id = ctx.add_image(
                png,
                caption=caption[:240],
                description="从 PDF 图注锚点裁切的原始矢量图",
            )
            if image_id:
                image_ids.append(image_id)
        except Exception as exc:
            ctx.warn(f"{title} 图注裁切失败（{type(exc).__name__}）")
    return image_ids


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
                if not images:
                    image_ids.extend(_caption_figure_assets(page, title, ctx))
                ctx.add_section(
                    title,
                    text,
                    table_ids=_table_assets(page, title, ctx),
                    image_ids=image_ids,
                    page_number=index,
                )
