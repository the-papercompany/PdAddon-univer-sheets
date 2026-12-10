"""router.py API 및 무결성 단위 테스트."""

from __future__ import annotations

import unittest
import zipfile
from io import BytesIO

from fastapi import FastAPI
from fastapi.testclient import TestClient

from _fake_core import FakeLibraryEnv, load_router_module


def _make_minimal_xlsx() -> bytes:
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types/>')
        zf.writestr("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8"?><workbook/>')
    return buf.getvalue()


VALID_XLSX = _make_minimal_xlsx()
VALID_CSV = "ID,제목\n1,선행연구\n".encode("utf-8")


class UniverRouterTest(unittest.TestCase):
    def setUp(self) -> None:
        self.env = FakeLibraryEnv()
        self.mod = load_router_module(self.env)
        self.app = FastAPI()
        self.app.include_router(self.mod.router)
        self.client = TestClient(self.app)

        with self.env.db_session() as conn:
            conn.execute(
                "INSERT INTO papers (id, title, authors, year, journal, doi, note, is_deleted) "
                "VALUES (1, '선행연구 정리', '김연구', '2026', '한국학회지', '10.1000/a', '핵심', 0)"
            )
            conn.execute(
                "INSERT INTO papers (id, title, authors, year, journal, doi, note, is_deleted) "
                "VALUES (2, '삭제 논문', '이삭제', '2025', '', '', '', 1)"
            )
            conn.execute(
                "INSERT INTO papers (id, title, authors, year, journal, doi, note, is_deleted) "
                "VALUES (3, '정확도 100% 검증', '박검증', '2026', 'Nature', '10.1000/b', '', 0)"
            )
            conn.execute("INSERT INTO collections (id, name) VALUES (10, '실험 데이터')")

            (self.env.attachments_dir / "c10_exp.xlsx").write_bytes(VALID_XLSX)
            (self.env.attachments_dir / "p1_ref.pdf").write_bytes(b"%PDF-1.7")

            conn.execute(
                """
                INSERT INTO collection_attachments (id, collection_id, filename, original_name, file_size, file_ext, created_at, updated_at)
                VALUES (201, 10, 'c10_exp.xlsx', '실험결과.xlsx', ?, 'xlsx', '2026-01-01 00:00:00', '2026-01-05 00:00:00')
                """,
                (len(VALID_XLSX),),
            )
            conn.execute(
                """
                INSERT INTO paper_attachments (id, paper_id, filename, original_name, file_size, file_ext, created_at, updated_at)
                VALUES (102, 1, 'p1_ref.pdf', '참고.pdf', 8, 'pdf', '2026-01-01 00:00:00', '2026-01-03 00:00:00')
                """
            )

    def tearDown(self) -> None:
        self.env.cleanup()

    def test_route_levels(self) -> None:
        levels = self.mod.router.route_levels
        self.assertEqual(levels[("GET", "/canvas/{file_path:path}")], 2)
        self.assertEqual(levels[("GET", "/sheets")], 2)
        self.assertEqual(levels[("GET", "/targets")], 2)
        self.assertEqual(levels[("GET", "/papers")], 2)
        self.assertEqual(levels[("GET", "/sheets/{kind}/{att_id}/raw")], 2)
        self.assertEqual(levels[("PUT", "/sheets/{kind}/{att_id}")], "3a")
        self.assertEqual(levels[("POST", "/sheets/{kind}/{owner_id}")], "3a")

    def test_serve_sheet_asset_and_block_traversal(self) -> None:
        res = self.client.get("/api/x/univer_sheets/canvas/index.html")
        self.assertEqual(res.status_code, 200)
        self.assertIn("text/html", res.headers["content-type"])
        self.assertEqual(res.headers.get("x-content-type-options"), "nosniff")

        for bad in ("../addon.json", "../../etc/passwd", ".hidden", "index.py"):
            r = self.client.get(f"/api/x/univer_sheets/canvas/{bad}")
            self.assertEqual(r.status_code, 404)

    def test_list_sheets_filters_supported_exts_only(self) -> None:
        res = self.client.get("/api/x/univer_sheets/sheets")
        self.assertEqual(res.status_code, 200)
        data = res.json()
        self.assertEqual(data["count"], 1)
        self.assertEqual(data["items"][0]["name"], "실험결과.xlsx")

    def test_papers_and_targets_escape_like_wildcards(self) -> None:
        res = self.client.get("/api/x/univer_sheets/papers", params={"q": "100%"})
        self.assertEqual(res.status_code, 200)
        items = res.json()["items"]
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["id"], 3)
        self.assertEqual(items[0]["venue"], "Nature")

        res_pct = self.client.get("/api/x/univer_sheets/targets", params={"q": "%"})
        self.assertEqual(res_pct.status_code, 200)
        self.assertEqual([p["id"] for p in res_pct.json()["papers"]], [3])

    def test_overwrite_validation_and_conflict(self) -> None:
        # 1) 비-ZIP 바이너리 거부
        bad1 = self.client.put("/api/x/univer_sheets/sheets/collection/201", content=b"not-a-zip")
        self.assertEqual(bad1.status_code, 400)

        # 2) [Content_Types].xml 없는 일반 ZIP 거부
        buf = BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("hello.txt", "world")
        bad2 = self.client.put("/api/x/univer_sheets/sheets/collection/201", content=buf.getvalue())
        self.assertEqual(bad2.status_code, 400)

        # 3) 오래된 expected_updated_at -> 409 Conflict
        stale = self.client.put(
            "/api/x/univer_sheets/sheets/collection/201?expected_updated_at=2025-01-01%2000:00:00",
            content=VALID_XLSX,
        )
        self.assertEqual(stale.status_code, 409)

        # 4) 정상 덮어쓰기
        ok = self.client.put(
            "/api/x/univer_sheets/sheets/collection/201?name=실험결과_수정.xlsx&expected_updated_at=2026-01-05%2000:00:00",
            content=VALID_XLSX,
        )
        self.assertEqual(ok.status_code, 200)
        self.assertEqual(ok.json()["name"], "실험결과_수정.xlsx")

    def test_create_xlsx_and_csv_sheet(self) -> None:
        res_x = self.client.post(
            "/api/x/univer_sheets/sheets/paper/1?name=정리표.xlsx",
            content=VALID_XLSX,
        )
        self.assertEqual(res_x.status_code, 200)
        created_x = res_x.json()
        self.assertEqual(created_x["ext"], "xlsx")

        raw_x = self.client.get(f"/api/x/univer_sheets/sheets/paper/{created_x['id']}/raw")
        self.assertEqual(raw_x.status_code, 200)
        self.assertEqual(raw_x.content, VALID_XLSX)

        res_c = self.client.post(
            "/api/x/univer_sheets/sheets/collection/10?name=목록.csv",
            content=VALID_CSV,
        )
        self.assertEqual(res_c.status_code, 200)
        self.assertEqual(res_c.json()["ext"], "csv")

        # 잘못된 UTF-8 CSV 거부
        bad_c = self.client.post(
            "/api/x/univer_sheets/sheets/collection/10?name=깨짐.csv",
            content=b"\xff\xfe\xfd",
        )
        self.assertEqual(bad_c.status_code, 400)

        # 삭제된 논문 거부
        deleted = self.client.post("/api/x/univer_sheets/sheets/paper/2?name=불가.xlsx", content=VALID_XLSX)
        self.assertEqual(deleted.status_code, 404)


if __name__ == "__main__":
    unittest.main()
