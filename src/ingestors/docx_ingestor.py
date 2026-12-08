"""Office Open XML Word text, tables, and embedded images in body order."""

from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .base import BaseIngestor, IngestContext

_BLIP = qn("a:blip")
_LEGACY_IMAGE = "{urn:schemas-microsoft-com:vml}imagedata"


def _images(element, part, caption: str, ctx: IngestContext) -> list[str]:
    image_ids = []
    for node in element.iter(_BLIP, _LEGACY_IMAGE):
        relation_id = node.get(qn("r:embed")) or node.get(qn("r:id"))
        relation = part.rels.get(relation_id)
        if relation is None or relation.is_external:
            continue
        try:
            image_id = ctx.add_image(relation.target_part.blob, caption=caption)
            if image_id:
                image_ids.append(image_id)
        except Exception as exc:
            ctx.warn(f"{caption} 内嵌图片提取失败（{type(exc).__name__}）")
    return image_ids


def _is_heading(paragraph: Paragraph) -> bool:
    props = paragraph._p.pPr
    level = props.find(qn("w:outlineLvl")) if props is not None else None
    if level is not None:
        value = level.get(qn("w:val"), "")
        return value in "012345678" and len(value) == 1
    style = paragraph.style
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        style_id = style.style_id.lower()
        if style_id == "title" or style_id.startswith("heading"):
            return True
        style = style.base_style
    return False


class DocxIngestor(BaseIngestor):
    source_type = "docx"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        document = Document(path)
        title = path.stem
        blocks: list[str] = []
        table_ids: list[str] = []
        image_ids: list[str] = []
        table_index = 0

        def flush() -> None:
            if blocks or table_ids or image_ids:
                ctx.add_section(title, "\n\n".join(blocks), table_ids=table_ids, image_ids=image_ids)
                blocks.clear()
                table_ids.clear()
                image_ids.clear()

        for item in document.iter_inner_content():
            if isinstance(item, Paragraph):
                text = item.text.strip()
                if text and _is_heading(item):
                    flush()
                    title = text
                    blocks.append(f"## {text}")
                elif text:
                    blocks.append(text)
                pictures = _images(item._p, item.part, title, ctx)
            else:
                table_index += 1
                table_title = f"{title} · 表格 {table_index}"
                try:
                    table_rows = [
                        [""] * row.grid_cols_before
                        + [cell.text.strip() for cell in row.cells]
                        + [""] * row.grid_cols_after
                        for row in item.rows
                    ]
                    if table_rows:
                        headers, *rows = table_rows
                        table_ids.append(ctx.add_table(table_title, headers, rows))
                        blocks.append(f"[表格：{table_title}]")
                except Exception as exc:
                    ctx.warn(f"{table_title} 提取失败（{type(exc).__name__}）")
                pictures = _images(item._tbl, item.part, table_title, ctx)
            if pictures:
                image_ids.extend(pictures)
                blocks.extend(f"[图片：{image_id}]" for image_id in pictures)
        flush()
