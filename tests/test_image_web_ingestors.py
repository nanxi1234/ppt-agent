from io import BytesIO
from unittest.mock import Mock

import httpx
from PIL import Image

from src.ingestors.base import IngestContext
from src.ingestors.image_ingestor import ImageIngestor
from src.ingestors.web_ingestor import WebIngestor
from src.llm_client import ModelError
from src.models import MediaUnderstanding, SourceBundle, SourceRecord


def make_context(tmp_path, *, vision=True, source_type="image"):
    model = Mock()
    model.available.return_value = vision
    source = SourceRecord(source_id="src_1", origin="示例来源", source_type=source_type)
    bundle = SourceBundle(bundle_id="job", sources=[source])
    return IngestContext(bundle, bundle.sources[0], tmp_path / "assets", model)


def image_bytes(fmt="PNG"):
    result = BytesIO()
    Image.new("RGB", (320, 240)).save(result, format=fmt)
    return result.getvalue()


def test_bitmap_uses_vision_png_but_preserves_reusable_original(tmp_path):
    path = tmp_path / "capture.bmp"
    path.write_bytes(image_bytes("BMP"))
    ctx = make_context(tmp_path)
    ctx.client.complete.return_value = MediaUnderstanding(
        caption="可用率表",
        content_markdown="区域 A：99.95%",
        vlm_description="两列数据表",
    )
    ImageIngestor().ingest(path, ctx)

    call = ctx.client.complete.call_args
    assert call.kwargs["mime_type"] == "image/png"
    assert call.kwargs["image"].startswith(b"\x89PNG\r\n\x1a\n")
    asset = ctx.bundle.images[0]
    assert asset.local_path.endswith(".bmp")
    assert asset.caption == "可用率表"
    assert asset.vlm_description == "两列数据表"
    section = ctx.bundle.sections[0]
    assert section.content_markdown == "区域 A：99.95%"
    assert section.related_image_ids == [asset.image_id]


def test_visual_model_failure_keeps_asset_and_image_metadata(tmp_path):
    path = tmp_path / "capture.png"
    path.write_bytes(image_bytes())
    ctx = make_context(tmp_path)
    ctx.client.complete.side_effect = ModelError("无响应")
    ImageIngestor().ingest(path, ctx)

    assert ctx.bundle.sections[0].related_image_ids == [ctx.bundle.images[0].image_id]
    assert "320 × 240" in ctx.bundle.sections[0].content_markdown
    assert ctx.bundle.sources[0].status == "partial"
    assert any("图片视觉解析失败" in warning for warning in ctx.bundle.warnings)


def test_web_extracts_article_and_figures_and_isolates_bad_image(tmp_path):
    requests = []
    html = b"""<!doctype html>
    <html><head><title>System report</title></head>
    <body><header><img src="/logo.png" alt="logo"></header><article>
    <h1>System report</h1>
    <p>The result contains six checkpoints. Operators observed an increase to 35 percent in the activity metric.</p>
    <figure><img src="deployment.png" alt="Deployment topology"><figcaption>Deployment topology</figcaption></figure>
    <p>The deployment record contains three regions and identifies 67 connected services.</p>
    <figure><img src="missing.png" alt="Unavailable chart"></figure>
    <p>The report attributes the increase to updated operating procedures and capacity planning.</p>
    </article></body></html>"""

    def route(request):
        requests.append(request.url.path)
        if request.url.path == "/report":
            return httpx.Response(302, headers={"location": "/articles/q4.html"})
        if request.url.path == "/articles/q4.html":
            return httpx.Response(200, content=html)
        if request.url.path == "/articles/deployment.png":
            return httpx.Response(200, content=image_bytes())
        return httpx.Response(404)

    ctx = make_context(tmp_path, source_type="web")
    WebIngestor(httpx.MockTransport(route)).ingest("https://test.example/report", ctx)
    assert requests == ["/report", "/articles/q4.html", "/articles/deployment.png", "/articles/missing.png"]
    section = ctx.bundle.sections[0]
    assert section.title == "System report"
    assert "35 percent" in section.content_markdown
    assert "67 connected services" in section.content_markdown
    assert section.related_image_ids == [ctx.bundle.images[0].image_id]
    assert ctx.bundle.images[0].caption == "Deployment topology"
    assert any("missing.png" in warning for warning in ctx.bundle.warnings)
