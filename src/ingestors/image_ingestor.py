"""Parse local screenshots and images and register reusable illustration assets."""

from io import BytesIO
from pathlib import Path

from PIL import Image, ImageOps

from ..llm_client import ModelError
from ..models import MediaUnderstanding
from ..prompts.media_understanding import IMAGE_PROMPT
from .base import BaseIngestor, IngestContext

_VISION_FORMATS = {"PNG": "image/png", "JPEG": "image/jpeg", "WEBP": "image/webp"}


def vision_payload(image: Image.Image, data: bytes) -> tuple[bytes, str]:
    mime = _VISION_FORMATS.get(image.format)
    if mime and image.getexif().get(274, 1) == 1:
        return data, mime
    output = BytesIO()
    ImageOps.exif_transpose(image).convert("RGBA").save(output, "PNG")
    return output.getvalue(), "image/png"


class ImageIngestor(BaseIngestor):
    source_type = "image"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        data = path.read_bytes()
        has_vision = ctx.client.available("vlm")
        with Image.open(BytesIO(data)) as image:
            width, height = image.size
            orientation = image.getexif().get(274, 1)
            if orientation in (5, 6, 7, 8):
                width, height = height, width
            if has_vision:
                vision_data, mime = vision_payload(image, data)

        image_id = ctx.add_image(data)
        interpretation = None
        if has_vision:
            try:
                interpretation = ctx.client.complete(
                    IMAGE_PROMPT, MediaUnderstanding, kind="vlm", image=vision_data, mime_type=mime,
                )
            except ModelError as exc:
                ctx.warn(f"图片视觉解析失败，已保留可用图片资产（{exc}）")
        else:
            ctx.warn("未配置视觉模型，图片仅记录尺寸及可用素材")

        title = path.stem
        content = f"图片 {path.name}，尺寸 {width} × {height} 像素。"
        if interpretation is not None:
            title = interpretation.caption or title
            content = interpretation.content_markdown or content
            if image_id is not None:
                ctx.add_image(data, caption=interpretation.caption, description=interpretation.vlm_description)
        ctx.add_section(title, content, image_ids=[image_id] if image_id else [])
