"""라우터 간 공유 헬퍼."""

from __future__ import annotations

import pyodbc
from fastapi import HTTPException


def ensure_exists(cur: pyodbc.Cursor, table: str, row_id: int, label: str) -> None:
    """`{table}.id = row_id` 행이 없으면 404."""
    cur.execute(f"SELECT 1 FROM {table} WHERE id = ?", row_id)
    if not cur.fetchone():
        raise HTTPException(status_code=404, detail=f"{label} not found")


def ensure_unique_name(
    cur: pyodbc.Cursor,
    table: str,
    name: str,
    label: str,
    exclude_id: int | None = None,
) -> None:
    """`{table}.name = name` 중복 시 409. exclude_id 가 주어지면 자기 자신 제외."""
    if exclude_id is None:
        cur.execute(f"SELECT 1 FROM {table} WHERE name = ?", name)
    else:
        cur.execute(f"SELECT 1 FROM {table} WHERE name = ? AND id <> ?", name, exclude_id)
    if cur.fetchone():
        raise HTTPException(status_code=409, detail=f"{label} name already exists")


def fetch_inserted_id(cur: pyodbc.Cursor) -> int:
    """`OUTPUT INSERTED.id` 결과 한 행에서 id 추출."""
    row = cur.fetchone()
    if not row:
        raise HTTPException(status_code=500, detail="Insert failed")
    return int(row[0])
