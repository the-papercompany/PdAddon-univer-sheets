"""스프레드시트 (Univer) — 서버 API (/api/x/univer_sheets/...)."""

from __future__ import annotations

import os
import re
import tempfile
import uuid
import zipfile
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from fastapi import HTTPException, Query, Request
from fastapi.responses import FileResponse

import backend.config as _backend_config
from backend.addons.sdk import Sdk
from backend.db.connection import db_session
from backend.routers.common import (
    get_attachment_block_limit_bytes,
    resolve_safe_attachment_path,
)

sdk = Sdk("univer_sheets")
router = sdk.router()

_SHEET_EXTS = ("xlsx", "csv", "tsv")
_SHEET_DIR = Path(__file__).resolve().parent / "sheet"

_ASSET_MEDIA: Dict[str, str] = {
    "html": "text/html; charset=utf-8",
    "js": "text/javascript; charset=utf-8",
    "css": "text/css; charset=utf-8",
    "wasm": "application/wasm",
    "woff2": "font/woff2",
    "woff": "font/woff",
    "svg": "image/svg+xml",
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "webp": "image/webp",
    "json": "application/json; charset=utf-8",
    "txt": "text/plain; charset=utf-8",
}

_SHEET_MEDIA: Dict[str, str] = {
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "csv": "text/csv; charset=utf-8",
    "tsv": "text/tab-separated-values; charset=utf-8",
}

_SAFE_NAME_RE = re.compile(r'[\\/:*?"<>|\x00-\x1f]+')


def _normalize_ext(raw_ext: str, filename: str) -> str:
    ext = str(raw_ext or "").strip().lower().lstrip(".")
    if not ext and filename and "." in filename:
        ext = filename.rsplit(".", 1)[-1].lower()
    return ext


def _escape_like(value: str) -> str:
    return value.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


def _sanitize_sheet_filename(filename: str, fallback_ext: str = "xlsx") -> Tuple[str, str, str]:
    raw = str(filename or "").strip().replace("\\", "/").rsplit("/", 1)[-1]
    cleaned = _SAFE_NAME_RE.sub("_", raw).strip(" .")
    fb = fallback_ext if fallback_ext in _SHEET_EXTS else "xlsx"
    if not cleaned:
        return f"sheet.{fb}", "sheet", fb

    ext = fb
    stem = cleaned
    if "." in cleaned:
        head, tail = cleaned.rsplit(".", 1)
        tail_l = tail.lower()
        if tail_l in _SHEET_EXTS:
            ext = tail_l
            stem = head
        else:
            stem = head
    stem = (stem.strip(" .") or "sheet")[:120]
    return f"{stem}.{ext}", stem, ext


def _validate_sheet_payload(data: bytes, ext: str) -> None:
    """저장 직전 .xlsx/.csv/.tsv 바이너리 구조를 검증한다."""
    if ext == "xlsx":
        if len(data) < 4 or data[:4] != b"PK\x03\x04":
            raise HTTPException(
                status_code=400,
                detail="올바른 XLSX 파일 형식이 아닙니다. 저장을 중단했습니다.",
            )
        try:
            with zipfile.ZipFile(BytesIO(data), "r") as zf:
                names = set(zf.namelist())
                if "[Content_Types].xml" not in names:
                    raise HTTPException(
                        status_code=400,
                        detail="XLSX 구조([Content_Types].xml)가 올바르지 않습니다. 저장을 중단했습니다.",
                    )
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(
                status_code=400,
                detail="손상된 XLSX 파일입니다. 저장을 중단했습니다.",
            ) from exc
    elif ext in ("csv", "tsv"):
        try:
            data.decode("utf-8")
        except UnicodeDecodeError as exc:
            raise HTTPException(
                status_code=400,
                detail="UTF-8 텍스트 형식이 아닙니다. 저장을 중단했습니다.",
            ) from exc
    else:
        raise HTTPException(status_code=400, detail="지원하지 않는 시트 확장자입니다.")


def _get_attachments_dir() -> Path:
    getter = getattr(_backend_config, "get_attachments_dir", None)
    if callable(getter):
        return Path(str(getter()))
    return Path(str(_backend_config.ATTACHMENTS_DIR))


def _get_max_upload_bytes() -> int:
    try:
        limit = int(get_attachment_block_limit_bytes())
        return limit if limit > 0 else 100 * 1024 * 1024
    except Exception:
        return 100 * 1024 * 1024


async def _read_bounded_body(request: Request, max_bytes: int) -> bytes:
    chunks: List[bytes] = []
    total = 0
    async for chunk in request.stream():
        if not chunk:
            continue
        total += len(chunk)
        if total > max_bytes:
            raise HTTPException(
                status_code=413,
                detail=f"파일 크기가 허용 한도({max_bytes // (1024 * 1024)}MB)를 넘었습니다.",
            )
        chunks.append(chunk)
    data = b"".join(chunks)
    if not data:
        raise HTTPException(status_code=400, detail="저장할 시트 데이터가 비어 있습니다.")
    return data


def _atomic_write_bytes(target_path: Path, data: bytes) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".univer_sheets_tmp_", dir=str(target_path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        try:
            tmp_path.unlink(missing_ok=True)
        except Exception:
            pass
        raise


def _resolve_sheet_asset(rel_path: str) -> Tuple[Path, str]:
    clean = str(rel_path or "").strip().lstrip("/")
    if not clean:
        clean = "index.html"
    parts = [p for p in clean.replace("\\", "/").split("/") if p]
    if not parts or any(p in (".", "..") or p.startswith(".") for p in parts):
        raise HTTPException(status_code=404, detail="Not Found")

    ext = parts[-1].rsplit(".", 1)[-1].lower() if "." in parts[-1] else ""
    if ext not in _ASSET_MEDIA:
        raise HTTPException(status_code=404, detail="Not Found")

    base = _SHEET_DIR.resolve()
    target = base.joinpath(*parts).resolve()
    if not target.is_relative_to(base) or not target.is_file():
        raise HTTPException(status_code=404, detail="Not Found")
    return target, ext


@router.get("/canvas/{file_path:path}", level=2)
def serve_sheet_asset(file_path: str):
    """번들된 Univer 정적 파일을 same-origin으로 서빙한다."""
    target, ext = _resolve_sheet_asset(file_path)
    is_immutable = file_path.startswith("assets/") and ext in ("js", "css", "woff2", "woff")
    cache_ctrl = "public, max-age=31536000, immutable" if is_immutable else "no-cache, must-revalidate"
    return FileResponse(
        str(target),
        media_type=_ASSET_MEDIA[ext],
        headers={"Cache-Control": cache_ctrl, "X-Content-Type-Options": "nosniff"},
    )


@router.get("/sheets", level=2)
def list_sheets():
    """현재 활성 서재의 논문·컬렉션 첨부 중 .xlsx/.csv/.tsv 목록을 반환한다."""
    items: List[Dict[str, Any]] = []
    with db_session() as conn:
        cur = conn.cursor()
        tables = {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}

        if "paper_attachments" in tables and "papers" in tables:
            cur.execute(
                """
                SELECT a.id, a.paper_id, a.filename, a.original_name, a.file_size, a.file_ext, a.updated_at,
                       p.title AS paper_title, p.authors AS paper_authors, p.year AS paper_year
                FROM paper_attachments a
                JOIN papers p ON p.id = a.paper_id
                WHERE COALESCE(p.is_deleted, 0) = 0
                ORDER BY a.updated_at DESC, a.id DESC
                """
            )
            for row in cur.fetchall():
                d = dict(row)
                ext = _normalize_ext(d.get("file_ext", ""), d.get("original_name") or d.get("filename") or "")
                if ext not in _SHEET_EXTS:
                    continue
                items.append({
                    "kind": "paper",
                    "id": d["id"],
                    "paper_id": d["paper_id"],
                    "collection_id": None,
                    "name": d.get("original_name") or d.get("filename") or f"sheet.{ext}",
                    "ext": ext,
                    "file_size": int(d.get("file_size") or 0),
                    "updated_at": d.get("updated_at") or "",
                    "owner_title": d.get("paper_title") or f"논문 #{d['paper_id']}",
                    "owner_meta": " · ".join(
                        p for p in (str(d.get("paper_authors") or "").strip(), str(d.get("paper_year") or "").strip()) if p
                    ),
                })

        if "collection_attachments" in tables and "collections" in tables:
            cur.execute(
                """
                SELECT a.id, a.collection_id, a.filename, a.original_name, a.file_size, a.file_ext, a.updated_at,
                       c.name AS collection_name
                FROM collection_attachments a
                JOIN collections c ON c.id = a.collection_id
                ORDER BY a.updated_at DESC, a.id DESC
                """
            )
            for row in cur.fetchall():
                d = dict(row)
                ext = _normalize_ext(d.get("file_ext", ""), d.get("original_name") or d.get("filename") or "")
                if ext not in _SHEET_EXTS:
                    continue
                items.append({
                    "kind": "collection",
                    "id": d["id"],
                    "paper_id": None,
                    "collection_id": d["collection_id"],
                    "name": d.get("original_name") or d.get("filename") or f"sheet.{ext}",
                    "ext": ext,
                    "file_size": int(d.get("file_size") or 0),
                    "updated_at": d.get("updated_at") or "",
                    "owner_title": d.get("collection_name") or f"컬렉션 #{d['collection_id']}",
                    "owner_meta": "컬렉션",
                })

    items.sort(key=lambda x: (str(x.get("updated_at") or ""), int(x.get("id") or 0)), reverse=True)
    return {"items": items, "count": len(items)}


def _format_paper_meta(d: Dict[str, Any]) -> str:
    authors = str(d.get("authors") or d.get("paper_authors") or "").strip()
    year = str(d.get("year") or d.get("paper_year") or "").strip()
    journal = str(d.get("journal") or d.get("paper_journal") or "").strip()
    volume = str(d.get("volume") or d.get("paper_volume") or "").strip()
    issue = str(d.get("issue") or d.get("paper_issue") or "").strip()
    vol_issue = ""
    if volume and issue:
        vol_issue = f"{volume}({issue})"
    elif volume:
        vol_issue = f"{volume}권" if volume.isdigit() else volume
    elif issue:
        vol_issue = f"{issue}호" if issue.isdigit() else issue
    venue = " ".join(p for p in (journal, vol_issue) if p)
    return " · ".join(p for p in (authors, year, venue) if p)


@router.get("/targets", level=2)
def list_targets(q: str = Query("", max_length=120), limit: int = Query(60, ge=1, le=200)):
    """저장 대상 논문·컬렉션 목록을 반환한다."""
    query = str(q or "").strip()
    like = f"%{_escape_like(query)}%"
    papers: List[Dict[str, Any]] = []
    collections: List[Dict[str, Any]] = []
    total_papers = 0
    total_collections = 0

    with db_session() as conn:
        cur = conn.cursor()
        tables = {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}

        if "papers" in tables:
            p_cols = {r[1] for r in cur.execute("PRAGMA table_info(papers)").fetchall()}
            has_journal = "journal" in p_cols
            has_volume = "volume" in p_cols
            has_issue = "issue" in p_cols
            sel_cols = ["id", "title", "authors", "year"]
            if has_journal:
                sel_cols.append("journal")
            if has_volume:
                sel_cols.append("volume")
            if has_issue:
                sel_cols.append("issue")
            col_sql = ", ".join(sel_cols)
            if query:
                where_parts = [
                    "title LIKE ? ESCAPE '\\'",
                    "COALESCE(authors, '') LIKE ? ESCAPE '\\'",
                    "COALESCE(year, '') LIKE ? ESCAPE '\\'",
                ]
                params: List[Any] = [like, like, like]
                if has_journal:
                    where_parts.append("COALESCE(journal, '') LIKE ? ESCAPE '\\'")
                    params.append(like)
                where_sql = " OR ".join(where_parts)
                total_papers = int(cur.execute(
                    f"SELECT COUNT(*) FROM papers WHERE COALESCE(is_deleted, 0) = 0 AND ({where_sql})",
                    tuple(params),
                ).fetchone()[0])
                cur.execute(
                    f"""
                    SELECT {col_sql}
                    FROM papers
                    WHERE COALESCE(is_deleted, 0) = 0
                      AND ({where_sql})
                    ORDER BY id DESC
                    LIMIT ?
                    """,
                    tuple(params + [int(limit)]),
                )
            else:
                total_papers = int(cur.execute(
                    "SELECT COUNT(*) FROM papers WHERE COALESCE(is_deleted, 0) = 0"
                ).fetchone()[0])
                cur.execute(
                    f"""
                    SELECT {col_sql}
                    FROM papers
                    WHERE COALESCE(is_deleted, 0) = 0
                    ORDER BY id DESC
                    LIMIT ?
                    """,
                    (int(limit),),
                )
            for row in cur.fetchall():
                d = dict(row)
                papers.append({
                    "kind": "paper",
                    "id": d["id"],
                    "title": d.get("title") or f"논문 #{d['id']}",
                    "meta": _format_paper_meta(d),
                })

        if "collections" in tables:
            if query:
                total_collections = int(cur.execute(
                    "SELECT COUNT(*) FROM collections WHERE name LIKE ? ESCAPE '\\'",
                    (like,),
                ).fetchone()[0])
                cur.execute(
                    "SELECT id, name FROM collections WHERE name LIKE ? ESCAPE '\\' ORDER BY id DESC LIMIT ?",
                    (like, int(limit)),
                )
            else:
                total_collections = int(cur.execute("SELECT COUNT(*) FROM collections").fetchone()[0])
                cur.execute("SELECT id, name FROM collections ORDER BY id DESC LIMIT ?", (int(limit),))
            for row in cur.fetchall():
                d = dict(row)
                collections.append({
                    "kind": "collection",
                    "id": d["id"],
                    "title": d.get("name") or f"컬렉션 #{d['id']}",
                    "meta": "컬렉션",
                })

    return {
        "papers": papers,
        "collections": collections,
        "total_papers": total_papers,
        "total_collections": total_collections,
    }


@router.get("/papers", level=2)
def list_papers_for_sheet(q: str = Query("", max_length=120), limit: int = Query(100, ge=1, le=500)):
    """시트 표 생성용 서재 논문 메타데이터를 반환한다."""
    query = str(q or "").strip()
    like = f"%{_escape_like(query)}%"
    rows_out: List[Dict[str, Any]] = []

    with db_session() as conn:
        cur = conn.cursor()
        tables = {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if "papers" not in tables:
            return {"items": [], "count": 0}

        cols = {r[1] for r in cur.execute("PRAGMA table_info(papers)").fetchall()}
        select_cols = ["id", "title"]
        for opt in ("authors", "year", "journal", "venue", "doi", "note", "memo"):
            if opt in cols:
                select_cols.append(opt)
        col_sql = ", ".join(select_cols)

        if query:
            where_parts = ["title LIKE ? ESCAPE '\\'"]
            params: List[Any] = [like]
            if "authors" in cols:
                where_parts.append("COALESCE(authors, '') LIKE ? ESCAPE '\\'")
                params.append(like)
            params.append(int(limit))
            cur.execute(
                f"SELECT {col_sql} FROM papers WHERE COALESCE(is_deleted, 0) = 0 AND ({' OR '.join(where_parts)}) ORDER BY id DESC LIMIT ?",
                tuple(params),
            )
        else:
            cur.execute(
                f"SELECT {col_sql} FROM papers WHERE COALESCE(is_deleted, 0) = 0 ORDER BY id DESC LIMIT ?",
                (int(limit),),
            )

        for row in cur.fetchall():
            d = dict(row)
            rows_out.append({
                "id": d["id"],
                "title": d.get("title") or f"논문 #{d['id']}",
                "authors": str(d.get("authors") or "").strip(),
                "year": str(d.get("year") or "").strip(),
                "venue": str(d.get("journal") or d.get("venue") or "").strip(),
                "doi": str(d.get("doi") or "").strip(),
                "note": str(d.get("note") or d.get("memo") or "").strip(),
            })

    return {"items": rows_out, "count": len(rows_out)}


def _fetch_sheet_row(kind: str, att_id: int) -> Dict[str, Any]:
    if kind not in ("paper", "collection"):
        raise HTTPException(status_code=400, detail="지원하지 않는 첨부 종류입니다.")
    with db_session() as conn:
        cur = conn.cursor()
        tables = {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if kind == "paper":
            if "paper_attachments" not in tables or "papers" not in tables:
                raise HTTPException(status_code=404, detail="시트를 찾을 수 없습니다.")
            cur.execute(
                """
                SELECT a.id, a.paper_id, a.filename, a.original_name, a.file_ext, a.updated_at
                FROM paper_attachments a
                JOIN papers p ON p.id = a.paper_id
                WHERE a.id = ? AND COALESCE(p.is_deleted, 0) = 0
                """,
                (int(att_id),),
            )
        else:
            if "collection_attachments" not in tables:
                raise HTTPException(status_code=404, detail="시트를 찾을 수 없습니다.")
            cur.execute(
                "SELECT id, collection_id, filename, original_name, file_ext, updated_at FROM collection_attachments WHERE id = ?",
                (int(att_id),),
            )
        row = cur.fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="시트를 찾을 수 없습니다.")
    return dict(row)


@router.get("/sheets/{kind}/{att_id}/raw", level=2)
def download_sheet_raw(kind: str, att_id: int):
    d = _fetch_sheet_row(kind, att_id)
    ext = _normalize_ext(d.get("file_ext", ""), d.get("original_name") or d.get("filename") or "")
    if ext not in _SHEET_EXTS:
        raise HTTPException(status_code=400, detail="지원하는 스프레드시트(.xlsx, .csv, .tsv) 파일이 아닙니다.")

    path = resolve_safe_attachment_path(_get_attachments_dir(), d["filename"])
    headers = {"Cache-Control": "no-store", "X-Content-Type-Options": "nosniff"}
    if d.get("updated_at"):
        headers["X-Attachment-Updated-At"] = str(d["updated_at"])
    return FileResponse(str(path), media_type=_SHEET_MEDIA[ext], headers=headers)


@router.put("/sheets/{kind}/{att_id}", level="3a")
async def overwrite_sheet(
    kind: str,
    att_id: int,
    request: Request,
    name: Optional[str] = Query(None),
    expected_updated_at: Optional[str] = Query(None),
):
    d = _fetch_sheet_row(kind, att_id)
    ext = _normalize_ext(d.get("file_ext", ""), d.get("original_name") or d.get("filename") or "")
    if ext not in _SHEET_EXTS:
        raise HTTPException(status_code=400, detail="지원하는 스프레드시트(.xlsx, .csv, .tsv) 파일이 아닙니다.")

    if expected_updated_at:
        cur_updated = str(d.get("updated_at") or "").strip()
        if cur_updated and cur_updated != str(expected_updated_at).strip():
            raise HTTPException(
                status_code=409,
                detail="시트를 연 뒤 외부에서 파일이 변경되었습니다. 다시 불러오거나 사본으로 저장해 주세요.",
            )

    data = await _read_bounded_body(request, _get_max_upload_bytes())
    _validate_sheet_payload(data, ext)

    target_path = resolve_safe_attachment_path(_get_attachments_dir(), d["filename"])
    orig_input = name or d.get("original_name") or d.get("filename") or f"sheet.{ext}"
    original_name, _stem, _ = _sanitize_sheet_filename(orig_input, fallback_ext=ext)
    if not original_name.lower().endswith(f".{ext}"):
        original_name = f"{original_name.rsplit('.', 1)[0]}.{ext}"

    _atomic_write_bytes(target_path, data)
    now_iso = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with db_session() as conn:
        cur = conn.cursor()
        table = "paper_attachments" if kind == "paper" else "collection_attachments"
        cur.execute(
            f"""
            UPDATE {table}
            SET original_name = ?, file_size = ?, file_ext = ?, updated_at = ?
            WHERE id = ?
            """,
            (original_name, len(data), ext, now_iso, int(att_id)),
        )

    return {
        "status": "ok",
        "kind": kind,
        "id": int(att_id),
        "name": original_name,
        "ext": ext,
        "file_size": len(data),
        "updated_at": now_iso,
    }


@router.post("/sheets/{kind}/{owner_id}", level="3a")
async def create_sheet(
    kind: str,
    owner_id: int,
    request: Request,
    name: str = Query("새 시트.xlsx"),
):
    if kind not in ("paper", "collection"):
        raise HTTPException(status_code=400, detail="지원하지 않는 저장 대상입니다.")

    original_name, stem, ext = _sanitize_sheet_filename(name, fallback_ext="xlsx")

    with db_session() as conn:
        cur = conn.cursor()
        tables = {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if kind == "paper":
            if "papers" not in tables or "paper_attachments" not in tables:
                raise HTTPException(status_code=404, detail="논문 테이블을 찾을 수 없습니다.")
            row = cur.execute(
                "SELECT id, title FROM papers WHERE id = ? AND COALESCE(is_deleted, 0) = 0",
                (int(owner_id),),
            ).fetchone()
            if not row:
                raise HTTPException(status_code=404, detail="대상 논문을 찾을 수 없습니다.")
            owner_title = dict(row).get("title") or f"논문 #{owner_id}"
        else:
            if "collections" not in tables or "collection_attachments" not in tables:
                raise HTTPException(status_code=404, detail="컬렉션 테이블을 찾을 수 없습니다.")
            row = cur.execute("SELECT id, name FROM collections WHERE id = ?", (int(owner_id),)).fetchone()
            if not row:
                raise HTTPException(status_code=404, detail="대상 컬렉션을 찾을 수 없습니다.")
            owner_title = dict(row).get("name") or f"컬렉션 #{owner_id}"

    data = await _read_bounded_body(request, _get_max_upload_bytes())
    _validate_sheet_payload(data, ext)

    attachments_dir = _get_attachments_dir()
    attachments_dir.mkdir(parents=True, exist_ok=True)
    ts_ms = int(datetime.now().timestamp() * 1000)
    prefix = "p" if kind == "paper" else "c"
    stored_filename = f"{prefix}{int(owner_id)}_{ts_ms}_{uuid.uuid4().hex[:6]}_{stem}.{ext}"
    target_path = attachments_dir / stored_filename

    _atomic_write_bytes(target_path, data)
    now_iso = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    try:
        with db_session() as conn:
            cur = conn.cursor()
            if kind == "paper":
                cur.execute(
                    """
                    INSERT INTO paper_attachments
                        (paper_id, filename, original_name, file_size, file_ext, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (int(owner_id), stored_filename, original_name, len(data), ext, now_iso, now_iso),
                )
            else:
                cur.execute(
                    """
                    INSERT INTO collection_attachments
                        (collection_id, filename, original_name, file_size, file_ext, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (int(owner_id), stored_filename, original_name, len(data), ext, now_iso, now_iso),
                )
            att_id = int(cur.lastrowid)
    except Exception:
        try:
            target_path.unlink(missing_ok=True)
        except Exception:
            pass
        raise

    return {
        "status": "ok",
        "kind": kind,
        "id": att_id,
        "paper_id": int(owner_id) if kind == "paper" else None,
        "collection_id": int(owner_id) if kind == "collection" else None,
        "owner_title": owner_title,
        "name": original_name,
        "ext": ext,
        "file_size": len(data),
        "updated_at": now_iso,
    }
