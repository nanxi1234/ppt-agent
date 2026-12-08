"""Readable text, code, and RTF ingestion."""

import re
from collections.abc import Iterator
from pathlib import Path

from charset_normalizer import from_bytes
from striprtf.striprtf import rtf_to_text

from .base import BaseIngestor, IngestContext

TEXT_SUFFIXES = {
    ".md", ".markdown", ".txt", ".json", ".jsonl", ".yaml", ".yml", ".xml",
    ".log", ".rtf", ".py", ".js", ".jsx", ".ts", ".tsx", ".java", ".c",
    ".cpp", ".h", ".hpp", ".cs", ".go", ".rs", ".sh", ".ps1", ".sql",
    ".rb", ".php", ".swift", ".kt", ".toml", ".ini", ".conf", ".css", ".html",
}
_HEADING = re.compile(r"(?m)^#{1,6}[ \t]+(.+)$")
_CHUNK_SIZE = 5_000


def decode_text(raw: bytes) -> str:
    if not raw:
        return ""
    # BOMs and UTF-8 are unambiguous; the detector handles GB18030/GBK and legacy encodings.
    for encoding, enabled in (
        ("utf-32", raw.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff"))),
        ("utf-16", raw.startswith((b"\xff\xfe", b"\xfe\xff"))),
        ("utf-8-sig", True),
    ):
        if enabled:
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError:
                continue
    match = from_bytes(raw).best()
    if match is None:
        raise ValueError("无法识别文本编码")
    return str(match)


def looks_like_text(prefix: bytes) -> bool:
    if b"\x00" in prefix:
        return False
    try:
        text = decode_text(prefix)
    except ValueError:
        return False
    controls = sum(not (char.isprintable() or char in "\t\r\n\f") for char in text)
    return controls <= len(text) * 0.01


def text_chunks(text: str) -> Iterator[str]:
    while len(text) > _CHUNK_SIZE:
        end = text.rfind("\n", _CHUNK_SIZE // 2, _CHUNK_SIZE)
        cut = end + 1 if end >= 0 else _CHUNK_SIZE
        yield text[:cut]
        text = text[cut:]
    if text:
        yield text


class TextIngestor(BaseIngestor):
    source_type = "text"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        raw = path.read_bytes()
        if path.suffix.lower() == ".rtf" or raw.lstrip().startswith(b"{\\rtf"):
            # Latin-1 preserves the original RTF bytes for code-page and escape processing.
            text = rtf_to_text(raw.decode("latin-1"))
        else:
            text = decode_text(raw)
        headings = list(_HEADING.finditer(text)) if path.suffix.lower() in (".md", ".markdown") else []
        groups = [(path.stem, text[:headings[0].start()] if headings else text)]
        for index, heading in enumerate(headings):
            stop = headings[index + 1].start() if index + 1 < len(headings) else len(text)
            groups.append((heading[1].strip(), text[heading.end():stop]))
        for title, content in groups:
            for index, chunk in enumerate(text_chunks(content.strip()), start=1):
                ctx.add_section(f"{title}（{index}）" if index > 1 else title, chunk)
        if not text.strip():
            ctx.warn("空文本")
