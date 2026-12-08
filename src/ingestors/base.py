"""Parser interface and per-source helpers for the normalized bundle."""

from abc import ABC, abstractmethod
from collections.abc import Iterable
from hashlib import md5
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile
import warnings

from PIL import Image

from ..llm_client import ModelClient
from ..models import ImageAsset, SourceBundle, SourceRecord, SourceSection, TableAsset


class BaseIngestor(ABC):
    source_type: str

    @abstractmethod
    def ingest(self, source: Path | str, ctx: "IngestContext") -> None:
        """Add source sections and assets to the provided context."""


class IngestContext:
    def __init__(
        self,
        bundle: SourceBundle,
        record: SourceRecord,
        assets_dir: Path,
        client: ModelClient,
        images_by_md5: dict[str, ImageAsset] | None = None,
    ) -> None:
        self.bundle = bundle
        self.record = record
        self.assets_dir = assets_dir.resolve()
        self.client = client
        self._images_by_md5 = (
            images_by_md5 if images_by_md5 is not None else {image.md5: image for image in bundle.images}
        )

    def warn(self, message: str) -> None:
        self.bundle.warnings.append(f"{self.record.origin}：{message}")
        if self.record.status == "success":
            self.record.status = "partial"

    def add_section(
        self,
        title: str,
        content_markdown: str,
        *,
        table_ids: Iterable[str] = (),
        image_ids: Iterable[str] = (),
        page_number: int | None = None,
    ) -> SourceSection:
        section = SourceSection(
            section_id=f"sec_{len(self.bundle.sections) + 1:03}",
            source_id=self.record.source_id, title=title,
            content_markdown=content_markdown,
            page_number=page_number,
            related_table_ids=list(dict.fromkeys(table_ids)),
            related_image_ids=list(dict.fromkeys(image_ids)),
        )
        self.bundle.sections.append(section)
        return section

    def add_table(
        self,
        title: str,
        headers: list[str],
        rows: list[list[str]],
        summary: str = "",
        *,
        source_page: int | None = None,
    ) -> str:
        table = TableAsset(
            table_id=f"tbl_{len(self.bundle.tables) + 1:03}",
            source_id=self.record.source_id, title=title, headers=headers, rows=rows, summary=summary,
            source_page=source_page,
        )
        self.bundle.tables.append(table)
        return table.table_id

    def add_image(
        self, data: bytes, caption: str = "", description: str = "", *,
        visual_context: str = "", source_page: int | None = None,
    ) -> str | None:
        digest = md5(data, usedforsecurity=False).hexdigest()
        if (existing := self._images_by_md5.get(digest)) is not None:
            if caption and not existing.caption:
                existing.caption = caption
            if description and not existing.vlm_description:
                existing.vlm_description = description
            if visual_context and not existing.visual_context:
                existing.visual_context = visual_context
            return existing.image_id

        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", Image.DecompressionBombWarning)
                with Image.open(BytesIO(data)) as image:
                    width, height = image.size
                    if image.getexif().get(274, 1) in (5, 6, 7, 8):
                        width, height = height, width
                    extension = {"JPEG": "jpg", "PNG": "png", "WEBP": "webp", "BMP": "bmp",
                                 "GIF": "gif", "TIFF": "tiff"}.get(image.format)
                with Image.open(BytesIO(data)) as image:
                    image.verify()
        except (OSError, SyntaxError, ValueError, Image.DecompressionBombError):
            self.warn("无法读取内嵌或下载的图片")
            return None
        if width * height > 50_000_000:
            self.warn("已跳过超过 5000 万像素的超大图片")
            return None
        if width < 150 or height < 150 or not 0.16 <= width / height <= 6.0:
            return None
        if extension is None:
            self.warn("已跳过不支持的图片编码")
            return None

        self.assets_dir.mkdir(parents=True, exist_ok=True)
        image_id = f"img_{digest}"
        target = self.assets_dir / f"{image_id}.{extension}"
        with NamedTemporaryFile(dir=self.assets_dir, delete=False) as handle:
            staging = Path(handle.name)
            try:
                handle.write(data)
                handle.close()
                staging.replace(target)
            finally:
                staging.unlink(missing_ok=True)
        asset = ImageAsset(
            image_id=image_id, source_id=self.record.source_id, local_path=str(target),
            md5=digest, width=width, height=height, aspect_ratio=width / height,
            caption=caption, vlm_description=description, visual_context=visual_context,
            source_page=source_page,
        )
        self.bundle.images.append(asset)
        self._images_by_md5[digest] = asset
        return image_id
