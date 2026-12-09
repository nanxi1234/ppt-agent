"""Search and inject the bundled PPT Master vector icon library.

Source: https://github.com/hugohe3/ppt-master (MIT).
"""

from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path

from pptx.util import Inches

from core.svg_slot_injector import inject_svg_into_slide_slot


ROOT = Path(__file__).resolve().parents[1]
ICON_ROOT = ROOT / "assets" / "icons"
RAW_ROOT = ICON_ROOT / "raw"
INDEX_PATH = ICON_ROOT / "icon_index.json"
ALIAS_PATH = ICON_ROOT / "zh_alias_map.json"
_DEFAULT_NAMES = ("sparkles", "layers", "circle-check")
_STYLE_ALIASES = {
    "outline": "tabler-outline",
    "tabler-outline": "tabler-outline",
    "filled": "tabler-filled",
    "tabler-filled": "tabler-filled",
    "chunk": "chunk-filled",
    "chunk-filled": "chunk-filled",
    "duotone": "phosphor-duotone",
    "phosphor-duotone": "phosphor-duotone",
    "brand": "simple-icons",
    "simple-icons": "simple-icons",
}


@lru_cache(maxsize=1)
def _catalog() -> tuple[list[dict], dict[str, str], dict[str, dict]]:
    if not RAW_ROOT.is_dir() or sum(1 for _path in RAW_ROOT.rglob("*.svg")) < 10_000:
        from scripts.ensure_ppt_master_icons import extract_archive

        extract_archive(ICON_ROOT / "raw.tar.gz", RAW_ROOT)
    payload = json.loads(INDEX_PATH.read_text(encoding="utf-8"))
    icons = payload.get("icons", [])
    aliases = json.loads(ALIAS_PATH.read_text(encoding="utf-8")) if ALIAS_PATH.is_file() else {}
    by_id = {icon["icon_id"]: icon for icon in icons}
    return icons, aliases, by_id


def _english_targets(query: str, aliases: dict[str, str]) -> list[str]:
    normalized = query.strip()
    if normalized in aliases:
        return [aliases[normalized]]
    matched = [
        target for source, target in aliases.items()
        if source.casefold() in normalized.casefold() or normalized.casefold() in source.casefold()
    ]
    english = [
        token.casefold()
        for token in re.split(r"[^A-Za-z0-9]+", normalized)
        if token
    ]
    return list(dict.fromkeys([*matched, *english]))


def _search(query: str, style: str, top_k: int) -> list[dict]:
    icons, aliases, _ = _catalog()
    targets = _english_targets(query, aliases)
    wanted_style = _STYLE_ALIASES.get(style.casefold(), style.casefold())
    ranked = []
    for icon in icons:
        name = icon["name"].casefold()
        style_pack = icon["style_pack"]
        tokens = icon["tokens"]
        score = 0
        if style_pack == wanted_style:
            score += 20
        for target in targets:
            if name == target:
                score += 100
            elif name.startswith(target):
                score += 70
            elif target in name:
                score += 50
            if target in tokens:
                score += 35
        if score:
            ranked.append((score, icon))
    if not ranked:
        for fallback in _DEFAULT_NAMES:
            ranked.extend(
                (10 + (30 if icon["style_pack"] == wanted_style else 0), icon)
                for icon in icons
                if icon["name"].casefold() == fallback
            )
    ranked.sort(key=lambda item: (-item[0], item[1]["style_pack"], item[1]["rel_path"]))
    result = []
    seen = set()
    for _, icon in ranked:
        if icon["icon_id"] in seen:
            continue
        seen.add(icon["icon_id"])
        item = dict(icon)
        item["path"] = str((RAW_ROOT / icon["rel_path"]).resolve())
        result.append(item)
        if len(result) >= top_k:
            break
    return result


def search_icons(query: str, style: str = "outline", top_k: int = 5) -> list[dict]:
    """Search by Chinese alias or English fuzzy name, never returning empty."""
    if top_k < 1:
        return []
    return _search(query, style, top_k)


def _hex(value: str, field: str) -> str:
    match = re.fullmatch(r"#?([0-9a-fA-F]{6})", value or "")
    if not match:
        raise ValueError(f"{field} must be a six-digit hex color")
    return f"#{match.group(1).upper()}"


def load_recolored_svg(
    icon_id: str,
    stroke_hex: str,
    fill_hex: str | None = None,
) -> str:
    """Load one indexed icon and recolor current/fixed SVG colors."""
    _, _, by_id = _catalog()
    icon = by_id.get(icon_id)
    if icon is None:
        raise KeyError(f"Unknown icon_id: {icon_id}")
    stroke = _hex(stroke_hex, "stroke_hex")
    fill = _hex(fill_hex, "fill_hex") if fill_hex else None
    path = (RAW_ROOT / icon["rel_path"]).resolve()
    try:
        path.relative_to(RAW_ROOT.resolve())
    except ValueError as exc:
        raise ValueError("Icon path escaped the raw icon root") from exc
    source = path.read_text(encoding="utf-8")
    source = source.replace("currentColor", stroke)
    source = re.sub(
        r'(stroke\s*=\s*["\'])(?!none\b)(#[0-9a-fA-F]{3,8}|[a-zA-Z]+)(["\'])',
        rf"\1{stroke}\3",
        source,
    )
    if fill:
        source = re.sub(
            r'(fill\s*=\s*["\'])(?!none\b|url\(#)(#[0-9a-fA-F]{3,8}|[a-zA-Z]+)(["\'])',
            rf"\1{fill}\3",
            source,
        )
    return source


def inject_icon_into_slide(
    slide,
    query_or_id: str,
    left_in: float,
    top_in: float,
    size_in: float,
    color_hex: str,
) -> bool:
    """Inject an icon as native editable vector shapes."""
    _, _, by_id = _catalog()
    icon_id = query_or_id if query_or_id in by_id else None
    if icon_id is None:
        matches = search_icons(query_or_id, top_k=1)
        if not matches:
            return False
        icon_id = matches[0]["icon_id"]
    svg = load_recolored_svg(icon_id, color_hex)
    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", icon_id)[-60:]
    count = inject_svg_into_slide_slot(
        slide,
        svg,
        Inches(left_in),
        Inches(top_in),
        Inches(size_in),
        Inches(size_in),
        group_name=f"EditableIcon_{safe_name}",
    )
    return count > 0
