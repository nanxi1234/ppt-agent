"""Optional concept-image generation with a deterministic local fallback."""

from __future__ import annotations

import base64
import io
import os
from dataclasses import dataclass
from pathlib import Path

import httpx
from PIL import Image, ImageDraw, ImageFont


@dataclass(frozen=True)
class HeroVisualResult:
    path: Path
    used_fallback: bool
    provider: str
    error: str | None = None


def _font_path() -> str | None:
    windows = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = [
        windows / "msyh.ttc",
        windows / "msyhbd.ttc",
        windows / "simhei.ttf",
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"),
        Path("/System/Library/Fonts/PingFang.ttc"),
    ]
    return next((str(path) for path in candidates if path.is_file()), None)


def _font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    path = _font_path()
    if path:
        return ImageFont.truetype(path, size=size)
    return ImageFont.load_default(size=size)


def _hex(value: str, fallback: str) -> tuple[int, int, int]:
    cleaned = value.strip().lstrip("#") if value else ""
    if len(cleaned) != 6:
        cleaned = fallback.lstrip("#")
    try:
        return tuple(int(cleaned[index:index + 2], 16) for index in (0, 2, 4))  # type: ignore[return-value]
    except ValueError:
        fallback = fallback.lstrip("#")
        return tuple(int(fallback[index:index + 2], 16) for index in (0, 2, 4))  # type: ignore[return-value]


def _mix(first: tuple[int, int, int], second: tuple[int, int, int], ratio: float) -> tuple[int, int, int]:
    return tuple(round(a + (b - a) * ratio) for a, b in zip(first, second))  # type: ignore[return-value]


def render_fallback_concept_card(
    title: str,
    bullets: list[str],
    palette: list[str],
    size_in: tuple[float, float],
    output_path: Path,
    *,
    dpi: int = 300,
) -> Path:
    width = max(640, round(size_in[0] * dpi))
    height = max(480, round(size_in[1] * dpi))
    accent = _hex(palette[0] if palette else "#2855A3", "#2855A3")
    secondary = _hex(palette[1] if len(palette) > 1 else "#4F8EF7", "#4F8EF7")
    paper = _hex(palette[2] if len(palette) > 2 else "#EEF5FF", "#EEF5FF")
    image = Image.new("RGB", (width, height), paper)
    draw = ImageDraw.Draw(image)
    top = _mix(paper, (255, 255, 255), 0.34)
    bottom = _mix(paper, accent, 0.18)
    for y in range(height):
        color = _mix(top, bottom, y / max(1, height - 1))
        draw.line((0, y, width, y), fill=color)
    margin = round(min(width, height) * 0.075)
    draw.rounded_rectangle(
        (margin, margin, width - margin, height - margin),
        radius=round(margin * 0.8),
        fill=_mix(paper, (255, 255, 255), 0.75),
        outline=_mix(accent, (255, 255, 255), 0.72),
        width=max(2, dpi // 70),
    )
    ribbon = (margin, margin, width - margin, round(height * 0.19))
    draw.rounded_rectangle(
        ribbon,
        radius=round(margin * 0.8),
        fill=accent,
    )
    draw.rectangle(
        (margin, round(height * 0.13), width - margin, round(height * 0.19)),
        fill=accent,
    )

    title_size = max(34, round(min(width, height) * 0.06))
    body_size = max(24, round(min(width, height) * 0.038))
    kicker_size = max(18, round(min(width, height) * 0.023))
    draw.text(
        (margin * 1.45, margin * 0.72),
        "RESEARCH VISUAL",
        fill=_mix((255, 255, 255), secondary, 0.35),
        font=_font(kicker_size),
        spacing=4,
    )
    title_box = (margin * 1.55, height * 0.25, width - margin * 1.55, height * 0.47)
    draw.multiline_text(
        (title_box[0], title_box[1]),
        title[:44] or "研究概念图",
        fill=_mix(accent, (0, 0, 0), 0.62),
        font=_font(title_size, bold=True),
        spacing=round(title_size * 0.32),
    )

    y = round(height * 0.52)
    for index, bullet in enumerate((bullets or ["围绕研究问题组织关键证据"])[:3]):
        center_x = margin * 1.45
        radius = max(14, body_size // 2)
        draw.ellipse(
            (center_x - radius, y + body_size * 0.12, center_x + radius, y + body_size * 1.12),
            fill=secondary if index else accent,
        )
        draw.text(
            (center_x + radius * 2.0, y),
            bullet[:52],
            fill=_mix(accent, (0, 0, 0), 0.55),
            font=_font(body_size),
        )
        y += round(body_size * 2.25)

    line_y = height - margin * 1.22
    draw.line((margin * 1.45, line_y, width - margin * 1.45, line_y), fill=_mix(accent, paper, 0.72), width=2)
    draw.text(
        (margin * 1.45, line_y + margin * 0.18),
        "PAPER-GROUNDED · EDITABLE FLOW",
        fill=_mix(accent, (255, 255, 255), 0.38),
        font=_font(kicker_size),
    )

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    image.save(output_path, "PNG", dpi=(dpi, dpi), optimize=True)
    return output_path


class HeroVisualEngine:
    """Generate one constrained concept image or immediately use the offline card."""

    def __init__(self, timeout: float = 28.0):
        self.timeout = timeout

    def _provider(self) -> tuple[str, str, str, str] | None:
        providers = [
            (
                "openai",
                os.getenv("HERO_IMAGE_API_KEY", os.getenv("OPENAI_IMAGE_API_KEY", "")),
                os.getenv("HERO_IMAGE_BASE_URL", os.getenv("OPENAI_IMAGE_BASE_URL", "https://api.openai.com/v1")),
                os.getenv("HERO_IMAGE_MODEL", "gpt-image-1"),
            ),
            (
                "siliconflow",
                os.getenv("SILICONFLOW_API_KEY", ""),
                os.getenv("SILICONFLOW_BASE_URL", "https://api.siliconflow.cn/v1"),
                os.getenv("SILICONFLOW_IMAGE_MODEL", "black-forest-labs/FLUX.1-schnell"),
            ),
            (
                "dashscope",
                os.getenv("DASHSCOPE_API_KEY", ""),
                os.getenv("DASHSCOPE_BASE_URL", "https://dashscope.aliyuncs.com/compatible-mode/v1"),
                os.getenv("DASHSCOPE_IMAGE_MODEL", "wanx2.1-t2i-turbo"),
            ),
        ]
        return next((item for item in providers if item[1]), None)

    @staticmethod
    def build_prompt(title: str, bullets: list[str], palette: list[str]) -> str:
        colors = ", ".join(palette[:4] or ["#2855A3", "#EEF5FF"])
        return (
            "A clean 2.5D isometric research concept illustration for an academic presentation. "
            f"Subject: {title}. Supporting ideas: {'; '.join(bullets[:3])}. "
            f"Brand palette: {colors}. Minimal vector-like geometry, generous negative space, "
            "professional, no people portraits. NO text, NO letters, NO numbers, NO watermarks, "
            "NO logos, NO stock-photo scenery."
        )

    def generate_concept(
        self,
        title: str,
        bullets: list[str],
        palette: list[str],
        size_in: tuple[float, float],
        output_path: Path,
        *,
        allow_remote: bool = True,
    ) -> HeroVisualResult:
        output_path = Path(output_path)
        provider = self._provider() if allow_remote else None
        if provider:
            name, key, base_url, model = provider
            try:
                response = httpx.post(
                    f"{base_url.rstrip('/')}/images/generations",
                    headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
                    json={
                        "model": model,
                        "prompt": self.build_prompt(title, bullets, palette),
                        "size": "1536x1024",
                        "n": 1,
                    },
                    timeout=self.timeout,
                )
                response.raise_for_status()
                payload = response.json()
                item = (payload.get("data") or [{}])[0]
                if item.get("b64_json"):
                    raw = base64.b64decode(item["b64_json"])
                elif item.get("url"):
                    downloaded = httpx.get(item["url"], timeout=self.timeout, follow_redirects=True)
                    downloaded.raise_for_status()
                    raw = downloaded.content
                else:
                    raise ValueError("生图接口没有返回图片数据")
                with Image.open(io.BytesIO(raw)) as generated:
                    generated.convert("RGB").save(output_path, "PNG")
                return HeroVisualResult(output_path, False, name)
            except (httpx.HTTPError, ValueError, KeyError, OSError) as exc:
                error = type(exc).__name__
            else:
                error = None
        else:
            error = "not_configured"
        render_fallback_concept_card(title, bullets, palette, size_in, output_path)
        return HeroVisualResult(output_path, True, "local_fallback", error)

