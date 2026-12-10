"""Paperdana 코어 모듈 테스트 대역(fake)."""

from __future__ import annotations

import importlib.util
import sqlite3
import sys
import tempfile
import types
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable, Dict, Tuple

from fastapi import APIRouter, HTTPException

ROOT = Path(__file__).resolve().parent.parent


class FakeLibraryEnv:
    def __init__(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.attachments_dir = self.root / "attachments"
        self.attachments_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = self.root / "library.db"
        self._init_db()

    def _init_db(self) -> None:
        with self.db_session() as conn:
            conn.executescript(
                """
                CREATE TABLE papers (
                    id INTEGER PRIMARY KEY,
                    title TEXT,
                    authors TEXT,
                    year TEXT,
                    journal TEXT,
                    doi TEXT,
                    note TEXT,
                    is_deleted INTEGER DEFAULT 0
                );
                CREATE TABLE collections (
                    id INTEGER PRIMARY KEY,
                    name TEXT
                );
                CREATE TABLE paper_attachments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    paper_id INTEGER NOT NULL,
                    filename TEXT NOT NULL,
                    original_name TEXT,
                    file_size INTEGER DEFAULT 0,
                    file_ext TEXT,
                    created_at TEXT,
                    updated_at TEXT
                );
                CREATE TABLE collection_attachments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    collection_id INTEGER NOT NULL,
                    filename TEXT NOT NULL,
                    original_name TEXT,
                    file_size INTEGER DEFAULT 0,
                    file_ext TEXT,
                    created_at TEXT,
                    updated_at TEXT
                );
                """
            )

    @contextmanager
    def db_session(self):
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        try:
            yield conn
            conn.commit()
        finally:
            conn.close()

    def cleanup(self) -> None:
        self._tmp.cleanup()


class _FakeAddonRouter(APIRouter):
    def __init__(self, prefix: str) -> None:
        super().__init__(prefix=prefix)
        self.route_levels: Dict[Tuple[str, str], Any] = {}

    def _wrap(self, method: str, path: str, level: Any = 2, **kwargs: Any) -> Callable:
        self.route_levels[(method, path)] = level
        return getattr(super(), method.lower())(path, **kwargs)

    def get(self, path: str, *, level: Any = 2, **kwargs: Any) -> Callable:  # type: ignore[override]
        return self._wrap("GET", path, level=level, **kwargs)

    def post(self, path: str, *, level: Any = "3a", **kwargs: Any) -> Callable:  # type: ignore[override]
        return self._wrap("POST", path, level=level, **kwargs)

    def put(self, path: str, *, level: Any = "3a", **kwargs: Any) -> Callable:  # type: ignore[override]
        return self._wrap("PUT", path, level=level, **kwargs)


def load_router_module(env: FakeLibraryEnv):
    backend_pkg = types.ModuleType("backend")
    config_mod = types.ModuleType("backend.config")
    config_mod.ATTACHMENTS_DIR = str(env.attachments_dir)
    config_mod.get_attachments_dir = lambda: env.attachments_dir

    addons_pkg = types.ModuleType("backend.addons")
    sdk_mod = types.ModuleType("backend.addons.sdk")

    class Sdk:
        def __init__(self, addon_id: str) -> None:
            self.addon_id = addon_id

        def router(self) -> _FakeAddonRouter:
            return _FakeAddonRouter(prefix=f"/api/x/{self.addon_id}")

    sdk_mod.Sdk = Sdk

    db_pkg = types.ModuleType("backend.db")
    conn_mod = types.ModuleType("backend.db.connection")
    conn_mod.db_session = env.db_session

    routers_pkg = types.ModuleType("backend.routers")
    common_mod = types.ModuleType("backend.routers.common")
    common_mod.get_attachment_block_limit_bytes = lambda: 50 * 1024 * 1024

    def resolve_safe_attachment_path(base_dir: Path, filename: str) -> Path:
        base = Path(base_dir).resolve()
        target = (base / str(filename or "")).resolve()
        if not target.is_relative_to(base) or not target.is_file():
            raise HTTPException(status_code=404, detail="파일을 찾을 수 없습니다.")
        return target

    common_mod.resolve_safe_attachment_path = resolve_safe_attachment_path

    sys.modules["backend"] = backend_pkg
    sys.modules["backend.config"] = config_mod
    sys.modules["backend.addons"] = addons_pkg
    sys.modules["backend.addons.sdk"] = sdk_mod
    sys.modules["backend.db"] = db_pkg
    sys.modules["backend.db.connection"] = conn_mod
    sys.modules["backend.routers"] = routers_pkg
    sys.modules["backend.routers.common"] = common_mod

    spec = importlib.util.spec_from_file_location("univer_sheets_router_under_test", ROOT / "router.py")
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod
