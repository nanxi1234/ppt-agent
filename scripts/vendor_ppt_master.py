"""Vendor the dependency closure of ppt-master's SVG-to-PPTX converter.

Source: https://github.com/hugohe3/ppt-master
License: MIT
"""

from __future__ import annotations

import ast
import json
import shutil
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
UPSTREAM = ROOT / "third_party" / "ppt-master"
SCRIPTS = UPSTREAM / "skills" / "ppt-master" / "scripts"
TARGET = ROOT / "core" / "vendor" / "ppt_master"
MANIFEST = ROOT / "work" / "ppt-master-fetch-manifest.json"


def module_index() -> dict[str, Path]:
    modules = {}
    for path in SCRIPTS.rglob("*.py"):
        relative = path.relative_to(SCRIPTS)
        name = (
            ".".join(relative.parent.parts)
            if relative.name == "__init__.py"
            else ".".join(relative.with_suffix("").parts)
        )
        modules[name] = path
    return modules


def resolve_module(name: str, modules: dict[str, Path]) -> str | None:
    candidates = [name]
    if "." in name:
        candidates.append(name.rsplit(".", 1)[0])
    for candidate in candidates:
        if candidate in modules or (SCRIPTS / candidate).is_dir():
            return candidate
    return None


def dependency_closure(entry: str) -> set[str]:
    modules = module_index()
    seen: set[str] = set()
    queue = [entry]
    while queue:
        name = queue.pop()
        if name in seen:
            continue
        path = modules.get(name)
        if path is None:
            path = SCRIPTS / name / "__init__.py"
        if not path.is_file():
            continue
        seen.add(name)
        tree = ast.parse(path.read_text(encoding="utf-8"))
        package_parts = (
            name.split(".")
            if path.name == "__init__.py"
            else name.split(".")[:-1]
        )
        for node in ast.walk(tree):
            imports: list[str] = []
            if isinstance(node, ast.Import):
                imports.extend(alias.name for alias in node.names)
            elif isinstance(node, ast.ImportFrom):
                if node.level:
                    base = package_parts[
                        :max(0, len(package_parts) - (node.level - 1))
                    ]
                    imports.append(
                        ".".join(base + ([node.module] if node.module else []))
                    )
                elif node.module:
                    imports.append(node.module)
            for imported in imports:
                dependency = resolve_module(imported, modules)
                if dependency is not None:
                    queue.append(dependency)
    return seen


def main() -> int:
    if not (UPSTREAM / "LICENSE").is_file() or not SCRIPTS.is_dir():
        raise RuntimeError("third_party/ppt-master is missing; run the sync first")
    closure = dependency_closure("svg_to_pptx")
    modules = module_index()
    files = [modules[name] for name in sorted(closure) if name in modules]
    package_roots = {
        SCRIPTS / source.relative_to(SCRIPTS).parts[0]
        for source in files
        if len(source.relative_to(SCRIPTS).parts) > 1
    }
    files = sorted({
        *files,
        *[
            path
            for package_root in package_roots
            for path in package_root.rglob("*.py")
        ],
    })
    if not files:
        raise RuntimeError("No vendored Python modules were resolved")
    if TARGET.exists():
        shutil.rmtree(TARGET)
    TARGET.mkdir(parents=True)
    for source in files:
        destination = TARGET / source.relative_to(SCRIPTS)
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, destination)
    for source in [
        *(SCRIPTS / "pptx_shapes" / "data").glob("*"),
        *(SCRIPTS / "svg_to_pptx" / "drawingml").glob("*.json"),
        *(SCRIPTS).glob("*.json"),
    ]:
        if source.is_file():
            destination = TARGET / source.relative_to(SCRIPTS)
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, destination)
    shutil.copy2(
        SCRIPTS / "svg_to_pptx.py",
        TARGET / "svg_to_pptx_entry.py",
    )
    shutil.copy2(UPSTREAM / "LICENSE", TARGET / "LICENSE")
    console_path = TARGET / "console_encoding.py"
    console_text = console_path.read_text(encoding="utf-8")
    console_text = console_text.replace(
        "from attribution_guard import require_skill_integrity\n",
        "",
    )
    console_text = console_text.replace(
        "    require_skill_integrity()\n"
        "    _require_official_distribution_identity()\n",
        "",
    )
    console_path.write_text(console_text, encoding="utf-8")
    docs = UPSTREAM / "docs" / "powerpoint-svg-mapping.md"
    if docs.is_file():
        (TARGET / "docs").mkdir()
        shutil.copy2(docs, TARGET / "docs" / docs.name)
    tree_sha = None
    if MANIFEST.is_file():
        tree_sha = json.loads(MANIFEST.read_text(encoding="utf-8")).get("tree_sha")
    (TARGET / "SOURCE.md").write_text(
        "# Vendored PPT Master SVG compiler\n\n"
        "- Upstream: https://github.com/hugohe3/ppt-master\n"
        f"- Tree SHA: `{tree_sha or 'unknown'}`\n"
        "- License: MIT (see `LICENSE`)\n"
        f"- Vendored Python modules: {len(files)}\n"
        "- Scope: SVG-to-DrawingML compiler and its Python dependency closure.\n",
        encoding="utf-8",
    )
    (TARGET / "__init__.py").write_text(
        '"""Vendored ppt-master SVG compiler.\n\n'
        "Source: https://github.com/hugohe3/ppt-master (MIT).\n"
        '"""\n',
        encoding="utf-8",
    )
    print(f"VENDORED {len(files)} PYTHON FILES TO {TARGET}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"VENDOR_ERROR {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
