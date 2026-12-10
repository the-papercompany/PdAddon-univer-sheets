"""버전·아이콘·SVG·안전장치·패키징 일관성 단위 테스트."""

from __future__ import annotations

import importlib.util
import json
import re
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from _fake_core import ROOT

SAFE_SVG_TAGS = {
    "svg", "g", "defs", "title", "desc",
    "path", "circle", "rect", "line", "polyline", "polygon", "ellipse",
    "lineargradient", "radialgradient", "stop", "clippath", "mask",
}

PAPERDANA_LUCIDE_ICONS = {
    "save-pen", "file-plus-corner", "download", "file", "file-down", "image",
    "ellipsis", "sheet", "external-link", "panel-right-dashed", "upload", "x",
    "info", "copy", "search", "chevron-up", "chevron-down", "plus", "minus",
    "file-text", "check", "refresh-cw",
}


def _load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class UniverConsistencyTest(unittest.TestCase):
    def test_hooks_status_ready(self) -> None:
        hooks = _load_module("univer_sheets_hooks", ROOT / "hooks.py")
        self.assertEqual(hooks.status(None), {"state": "ready"})

    def test_version_sync(self) -> None:
        manifest = json.loads((ROOT / "addon.json").read_text(encoding="utf-8"))
        version = manifest["version"]
        self.assertEqual(manifest["id"], "univer_sheets")
        main_js = (ROOT / "static" / "main.js").read_text(encoding="utf-8")
        self.assertIn(f"const ADDON_VERSION = '{version}';", main_js)

    def test_lucide_icons_exist_in_paperdana_bundle(self) -> None:
        main_js = (ROOT / "static" / "main.js").read_text(encoding="utf-8")
        used = set(re.findall(r"api\.icon\(['\"]([a-z0-9-]+)['\"]", main_js))
        self.assertTrue(used)
        self.assertEqual(used - PAPERDANA_LUCIDE_ICONS, set())

    def test_main_js_safety_guards_and_no_inline_style(self) -> None:
        main_js = (ROOT / "static" / "main.js").read_text(encoding="utf-8")
        self.assertIn("resetSheetState()", main_js)
        self.assertIn("sheetEpoch", main_js)
        self.assertIn("markSaved', { rev: exported.rev }", main_js)
        self.assertIn("event.source !== frameEl.contentWindow", main_js)
        self.assertIn("sanitizeSheetLabel(", main_js)
        self.assertNotIn("style=", main_js)

        fe_main = (ROOT / "frontend-src" / "src" / "main.js").read_text(encoding="utf-8")
        self.assertIn("endEditingAsync(true)", fe_main)
        self.assertIn("activeSheetId", fe_main)

        fe_conv = (ROOT / "frontend-src" / "src" / "convert.js").read_text(encoding="utf-8")
        self.assertIn("decodeDelimitedText(", fe_conv)
        self.assertIn("sanitizeSheetName(", fe_conv)

    def test_icon_svg_uses_safe_tags_only(self) -> None:
        manifest = json.loads((ROOT / "addon.json").read_text(encoding="utf-8"))
        icon_cfg = manifest.get("icon")
        icon_names = (
            sorted({str(v) for v in icon_cfg.values() if v})
            if isinstance(icon_cfg, dict)
            else [str(icon_cfg)]
        )
        self.assertTrue(icon_names)
        for name in icon_names:
            icon_path = ROOT / "static" / name
            self.assertTrue(icon_path.is_file(), f"Missing icon file: {icon_path}")
            tree = ET.parse(icon_path)
            for elem in tree.iter():
                tag = elem.tag.split("}")[-1].lower()
                self.assertIn(tag, SAFE_SVG_TAGS, f"Disallowed SVG tag in {name}: {tag}")

    def test_sheet_index_has_no_inline_script(self) -> None:
        html = (ROOT / "sheet" / "index.html").read_text(encoding="utf-8")
        for m in re.finditer(r"<script([^>]*)>([\s\S]*?)</script>", html, re.IGNORECASE):
            attrs, body = m.group(1), m.group(2).strip()
            self.assertIn("src=", attrs.lower(), f"Inline script found: {body[:60]}")
            self.assertEqual(body, "", f"Non-empty inline script body: {body[:60]}")

    def test_package_zip_build_and_constraints(self) -> None:
        pkg = _load_module("univer_sheets_package", ROOT / "package.py")
        with tempfile.TemporaryDirectory() as tmp:
            out = pkg.build_zip(ROOT, Path(tmp))
            self.assertTrue(out.is_file())
            self.assertLess(out.stat().st_size, pkg.MAX_ZIP_BYTES)
            with zipfile.ZipFile(out, "r") as zf:
                names = zf.namelist()
                self.assertLess(len(names), pkg.MAX_FILES)
                self.assertIn("univer_sheets/addon.json", names)
                self.assertIn("univer_sheets/LICENSE", names)
                self.assertIn("univer_sheets/sheet/index.html", names)
                for n in names:
                    self.assertFalse(n.startswith("univer_sheets/tests/"))
                    self.assertFalse(n.startswith("univer_sheets/frontend-src/"))


if __name__ == "__main__":
    unittest.main()
