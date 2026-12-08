"""Fetch a web article and its primary content images."""

from pathlib import Path
from urllib.parse import urljoin

import httpx

from .base import BaseIngestor, IngestContext

_HTML_BYTES_LIMIT = 8 * 1024 * 1024
_IMAGE_BYTES_LIMIT = 12 * 1024 * 1024
_MAX_IMAGE_REQUESTS = 12
_MAX_IMAGES = 6


def _http_url(value: str) -> httpx.URL:
    url = httpx.URL(value)
    if url.scheme not in ("http", "https") or not url.host or url.userinfo:
        raise ValueError("网页或图片地址必须使用不含登录信息的 HTTP(S) URL")
    return url


def _fetch(client: httpx.Client, url: httpx.URL, byte_limit: int) -> tuple[bytes, str]:
    with client.stream("GET", url) as response:
        response.raise_for_status()
        if int(response.headers.get("content-length") or 0) > byte_limit:
            raise ValueError(f"响应超过 {byte_limit // (1024 * 1024)} MiB")
        data = bytearray()
        for chunk in response.iter_bytes(chunk_size=64 * 1024):
            if len(data) + len(chunk) > byte_limit:
                raise ValueError(f"响应超过 {byte_limit // (1024 * 1024)} MiB")
            data.extend(chunk)
        return bytes(data), str(response.url)


class WebIngestor(BaseIngestor):
    source_type = "web"

    def __init__(self, transport: httpx.BaseTransport | None = None) -> None:
        self._transport = transport

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        from trafilatura import bare_extraction

        url = _http_url(str(source))
        with httpx.Client(
            follow_redirects=True, max_redirects=5, timeout=httpx.Timeout(15.0, connect=5.0),
            headers={"User-Agent": "PPT-Agent/0.1"}, transport=self._transport,
        ) as client:
            data, final_url = _fetch(client, url, _HTML_BYTES_LIMIT)
            article = bare_extraction(
                data, url=final_url, include_comments=False, include_images=True,
                include_formatting=True, include_links=True, with_metadata=True,
            )
            if article is None or not article.text or not article.text.strip():
                raise ValueError("未提取到网页正文")

            candidates = []
            if article.body is not None:
                candidates.extend(
                    (element.get("src"), element.get("alt") or element.get("title") or "")
                    for element in article.body.iter("graphic")
                )
            if article.image:
                candidates.append((article.image, article.title or ""))

            image_ids = []
            seen_urls = set()
            for image_url, caption in candidates:
                if not image_url:
                    continue
                try:
                    resolved = _http_url(urljoin(final_url, image_url)).copy_with(fragment=None)
                except (ValueError, httpx.InvalidURL):
                    continue
                if resolved in seen_urls:
                    continue
                if len(seen_urls) == _MAX_IMAGE_REQUESTS or len(image_ids) == _MAX_IMAGES:
                    break
                seen_urls.add(resolved)
                try:
                    image_data, _ = _fetch(client, resolved, _IMAGE_BYTES_LIMIT)
                    image_id = ctx.add_image(image_data, caption=caption)
                except (httpx.HTTPError, OSError, ValueError) as exc:
                    ctx.warn(f"网页配图下载或解析失败：{resolved}（{type(exc).__name__}）")
                    continue
                if image_id and image_id not in image_ids:
                    image_ids.append(image_id)

        ctx.add_section(article.title or final_url, article.text.strip(), image_ids=image_ids)
