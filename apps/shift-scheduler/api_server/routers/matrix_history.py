"""스킬 매트릭스 변경 이력 엔드포인트."""

from __future__ import annotations

import json
import logging
from typing import Any

import pyodbc
from fastapi import APIRouter, HTTPException, Query

import db
from models import MatrixHistoryIn, MatrixHistoryMeta, MatrixHistoryOut
from routers._common import fetch_inserted_id

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/matrix-history", tags=["matrix-history"])


def _safe_int(value: Any, default: int = 1) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _build_worker_rows(snapshot_id: int, workers: list) -> tuple[list[tuple], list[tuple]]:
    worker_rows: list[tuple] = []
    op_rows:     list[tuple] = []

    for w in workers:
        if not isinstance(w, dict):
            continue
        name = str(w.get("name", "")).strip()
        if not name:
            continue
        worker_id = w.get("id") if isinstance(w.get("id"), int) else None
        lev   = _safe_int(w.get("lev", 1), 1)
        shift = str(w.get("shift", "Morning"))
        worker_rows.append((snapshot_id, worker_id, name, lev, shift))

        ops = w.get("ops")
        if isinstance(ops, dict):
            for op_name, op_level in ops.items():
                try:
                    op_rows.append((
                        snapshot_id, worker_id, name,
                        str(op_name), int(op_level),
                    ))
                except (TypeError, ValueError):
                    continue

    return worker_rows, op_rows


def _build_supervisor_rows(snapshot_id: int, supervisors: list) -> list[tuple]:
    rows: list[tuple] = []
    for s in supervisors:
        if not isinstance(s, dict):
            continue
        name = str(s.get("name", "")).strip()
        if not name:
            continue
        sup_id = s.get("id") if isinstance(s.get("id"), int) else None
        shift  = str(s.get("shift", "Both"))
        role   = str(s.get("role", "site"))
        rows.append((snapshot_id, sup_id, name, shift, role))
    return rows


def _insert_normalized(
    cur: pyodbc.Cursor,
    snapshot_id: int,
    workers: list,
    supervisors: list,
) -> None:
    worker_rows, op_rows = _build_worker_rows(snapshot_id, workers)
    sup_rows = _build_supervisor_rows(snapshot_id, supervisors)

    cur.fast_executemany = True

    if worker_rows:
        cur.executemany(
            "INSERT INTO worker_matrix_history_workers "
            "(snapshot_id, worker_id, name, lev, shift) "
            "VALUES (?, ?, ?, ?, ?)",
            worker_rows,
        )
    if op_rows:
        cur.executemany(
            "INSERT INTO worker_matrix_history_ops "
            "(snapshot_id, worker_id, name, op_name, op_level) "
            "VALUES (?, ?, ?, ?, ?)",
            op_rows,
        )
    if sup_rows:
        cur.executemany(
            "INSERT INTO worker_matrix_history_supervisors "
            "(snapshot_id, supervisor_id, name, shift, role) "
            "VALUES (?, ?, ?, ?, ?)",
            sup_rows,
        )


# ── POST /matrix-history ──────────────────────────────────────
@router.post("/", response_model=MatrixHistoryMeta, status_code=201)
def create_snapshot(body: MatrixHistoryIn):
    """workers/supervisors 스냅샷 저장 (blob + 정규화 테이블 동시)."""
    workers_str     = json.dumps(body.workers, ensure_ascii=False)
    supervisors_str = json.dumps(body.supervisors, ensure_ascii=False)

    try:
        with db.get_db() as cur:
            cur.execute(
                "INSERT INTO worker_matrix_history (workers_json, supervisors_json) "
                "OUTPUT INSERTED.id, CONVERT(NVARCHAR(30), INSERTED.snapshot_at, 120) "
                "VALUES (?, ?)",
                workers_str, supervisors_str,
            )
            row = cur.fetchone()
            if not row:
                raise HTTPException(status_code=500, detail="Insert failed")
            snapshot_id = int(row[0])
            snapshot_at = str(row[1])

            _insert_normalized(cur, snapshot_id, body.workers, body.supervisors)
    except HTTPException:
        raise
    except Exception as exc:
        logger.exception("[matrix-history] create_snapshot 실패")
        raise HTTPException(status_code=500, detail="Failed to create snapshot") from exc

    return {"id": snapshot_id, "snapshot_at": snapshot_at}


# ── GET /matrix-history ───────────────────────────────────────
@router.get("/", response_model=list[MatrixHistoryMeta])
def list_snapshots(
    limit:  int = Query(0,  ge=0,  le=10000,
                        description="0 = 전체"),
    offset: int = Query(0,  ge=0),
):
    """스냅샷 목록 (최신순)."""
    query = (
        "SELECT id, CONVERT(NVARCHAR(30), snapshot_at, 120) AS snapshot_at "
        "FROM worker_matrix_history ORDER BY snapshot_at DESC"
    )
    params: list = []
    if limit > 0:
        query += " OFFSET ? ROWS FETCH NEXT ? ROWS ONLY"
        params.extend([offset, limit])

    with db.get_db() as cur:
        cur.execute(query, *params)
        return [{"id": r.id, "snapshot_at": str(r.snapshot_at)} for r in cur.fetchall()]


# ── GET /matrix-history/{id} ─────────────────────────────────
@router.get("/{snapshot_id}", response_model=MatrixHistoryOut)
def get_snapshot(snapshot_id: int):
    """특정 스냅샷 상세 조회 (blob 기준)."""
    with db.get_db() as cur:
        cur.execute(
            "SELECT id, CONVERT(NVARCHAR(30), snapshot_at, 120) AS snapshot_at, "
            "workers_json, supervisors_json "
            "FROM worker_matrix_history WHERE id = ?",
            snapshot_id,
        )
        row = cur.fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Snapshot not found")

        try:
            workers = json.loads(row.workers_json) if row.workers_json else []
        except (ValueError, TypeError):
            workers = []
        try:
            supervisors = json.loads(row.supervisors_json) if row.supervisors_json else []
        except (ValueError, TypeError):
            supervisors = []

        return {
            "id":          int(row.id),
            "snapshot_at": str(row.snapshot_at),
            "workers":     workers,
            "supervisors": supervisors,
        }
