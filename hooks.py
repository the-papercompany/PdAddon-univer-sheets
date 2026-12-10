"""스프레드시트 (Univer) — Paperdana 애드온 훅."""

from __future__ import annotations

from typing import Any, Dict


def status(_ctx: Any = None) -> Dict[str, str]:
    """애드온 준비 상태를 반환한다."""
    return {"state": "ready"}
