"""Restore the bundled PPT Master SVG archive when raw assets are absent."""

from __future__ import annotations

import argparse
import shutil
import sys
import tarfile
from pathlib import Path, PurePosixPath


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_ARCHIVE = ROOT / "assets" / "icons" / "raw.tar.gz"
DEFAULT_RAW = ROOT / "assets" / "icons" / "raw"
MIN_ICON_FILES = 10_000


def _safe_target(root: Path, member_name: str) -> Path:
    parts = [
        part
        for part in PurePosixPath(member_name.replace("\\", "/")).parts
        if part not in {"", "."}
    ]
    if not parts or PurePosixPath(member_name).is_absolute() or ".." in parts:
        raise ValueError(f"Unsafe archive member: {member_name}")
    target = (root / Path(*parts)).resolve()
    if not target.is_relative_to(root.resolve()):
        raise ValueError(f"Archive member escaped target: {member_name}")
    return target


def extract_archive(archive_path: Path, raw_root: Path) -> int:
    if raw_root.is_dir():
        existing = sum(1 for _path in raw_root.rglob("*.svg"))
        if existing >= MIN_ICON_FILES:
            return 0
        shutil.rmtree(raw_root)
    elif raw_root.exists():
        raw_root.unlink()
    if not archive_path.is_file():
        raise FileNotFoundError(
            f"Missing {archive_path}; run scripts/sync_ppt_master_icons.py first."
        )
    raw_root.mkdir(parents=True, exist_ok=True)
    count = 0
    try:
        with tarfile.open(archive_path, "r:gz") as archive:
            for member in archive:
                if member.isdir() and member.name.replace("\\", "/").rstrip("/") in {"", "."}:
                    continue
                target = _safe_target(raw_root, member.name)
                if member.isdir():
                    target.mkdir(parents=True, exist_ok=True)
                    continue
                if not member.isfile():
                    raise ValueError(f"Unsupported archive member: {member.name}")
                target.parent.mkdir(parents=True, exist_ok=True)
                source = archive.extractfile(member)
                if source is None:
                    raise ValueError(f"Archive member has no payload: {member.name}")
                with source, target.open("wb") as destination:
                    shutil.copyfileobj(source, destination)
                count += 1
    except Exception:
        shutil.rmtree(raw_root, ignore_errors=True)
        raise
    return count


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--archive", type=Path, default=DEFAULT_ARCHIVE)
    parser.add_argument("--raw", type=Path, default=DEFAULT_RAW)
    args = parser.parse_args()
    count = extract_archive(args.archive.resolve(), args.raw.resolve())
    if count:
        print(f"RESTORED_ICONS={count} TARGET={args.raw.resolve()}")
    else:
        print(f"ICON_ASSETS_PRESENT={args.raw.resolve()}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"ICON_RESTORE_ERROR {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
