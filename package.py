"""Paperdana 애드온 설치용 ZIP 패키저 (dist/univer_sheets-<version>.zip)."""

from __future__ import annotations

import json
import os
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DIST_DIR = ROOT / "dist"

ALLOWED_EXTS = {
    ".py", ".js", ".css", ".json", ".md", ".wasm",
    ".svg", ".png", ".webp", ".jpg", ".jpeg", ".txt",
    ".woff2", ".woff", ".html", ".map",
}
ALLOWED_BASENAMES = {"LICENSE", "NOTICE", "COPYING"}
SKIP_DIRS = {
    "__pycache__", ".git", ".github", "tests", "dist", "build",
    ".vscode", ".idea", "stubs", "tools", "frontend-src", "node_modules",
}
SKIP_FILES = {"package.py", ".gitignore", ".DS_Store"}

MAX_ZIP_BYTES = 150 * 1024 * 1024
MAX_FILES = 2000


def build_zip(root: Path = ROOT, out_dir: Path = DIST_DIR) -> Path:
    manifest = json.loads((root / "addon.json").read_text(encoding="utf-8"))
    addon_id = manifest["id"]
    version = manifest["version"]

    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"{addon_id}-{version}.zip"

    entries: list[tuple[Path, str]] = []
    for dirpath, dirnames, filenames in os.walk(root):
        rel_dir = Path(dirpath).relative_to(root)
        dirnames[:] = sorted(d for d in dirnames if d not in SKIP_DIRS and not d.startswith("."))
        for fname in sorted(filenames):
            if fname.startswith(".") or (rel_dir == Path(".") and fname in SKIP_FILES):
                continue
            fpath = Path(dirpath) / fname
            ext = fpath.suffix.lower()
            if ext not in ALLOWED_EXTS and fname.upper() not in ALLOWED_BASENAMES:
                continue
            arcname = f"{addon_id}/{(rel_dir / fname).as_posix()}" if rel_dir != Path(".") else f"{addon_id}/{fname}"
            entries.append((fpath, arcname))

    if len(entries) > MAX_FILES:
        raise RuntimeError(f"패키지 파일 수({len(entries)})가 한도({MAX_FILES})를 초과했습니다.")

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for fpath, arcname in entries:
            zf.write(fpath, arcname=arcname)

    size = out_path.stat().st_size
    if size > MAX_ZIP_BYTES:
        raise RuntimeError(f"패키지 크기({size}B)가 한도({MAX_ZIP_BYTES}B)를 초과했습니다.")
    return out_path


if __name__ == "__main__":
    zip_path = build_zip()
    print(f"Built {zip_path} ({zip_path.stat().st_size / (1024 * 1024):.2f} MB)")
