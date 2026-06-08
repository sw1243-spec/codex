"""스케줄 CRUD 엔드포인트."""

from __future__ import annotations

import json
import re
from typing import Any

import pyodbc
from fastapi import APIRouter, HTTPException, Query

import db
from models import ScheduleIn, ScheduleMeta, ScheduleOut
from routers._common import fetch_inserted_id

router = APIRouter(prefix="/schedules", tags=["schedules"])

# 특수 키 prefix — schedule_assignments 에 넣지 않음
_SPECIAL_KEY_PREFIXES = ("__",)

# Morning → 1st Shift, Night → 2nd Shift
_SHIFT_DISPLAY = {"Morning": "1st Shift", "Night": "2nd Shift"}

_SCHEDULE_COLS = (
    "id, shift_date, shift_type, slot_time, is_line_issue, "
    "raw_json, line_change_log, created_at, updated_at"
)


def _to_shift_display(shift_type: str) -> str:
    return _SHIFT_DISPLAY.get(shift_type, shift_type)


def _extract_op_code(op_name: str) -> str | None:
    """Op 이름에서 숫자만 추출. 예: 'Op 10/20' → '1020'."""
    digits = re.sub(r"[^0-9]", "", op_name)
    return digits or None


def _build_assignment_rows(
    schedule_id: int,
    shift_date: str,
    shift_type: str,
    raw_json: dict,
) -> list[tuple]:
    """raw_json 에서 schedule_assignments 에 INSERT 할 행 목록 생성."""
    shift_display = _to_shift_display(shift_type)
    rows: list[tuple] = []

    for key, value in raw_json.items():
        if any(key.startswith(p) for p in _SPECIAL_KEY_PREFIXES):
            continue
        if "|" not in key:
            continue

        station_op, line = (s.strip() for s in key.split("|", 1))

        worker = value.get("worker") if isinstance(value, dict) else None
        if not isinstance(worker, dict) or not worker.get("name"):
            continue

        operator_no = worker.get("id")
        if not isinstance(operator_no, int) or operator_no <= 0:
            operator_no = None

        name = str(worker.get("name", "")).strip() or None

        rows.append((
            schedule_id,
            shift_date,
            shift_display,
            line,
            station_op,
            _extract_op_code(station_op),
            operator_no,
            name,
        ))
    return rows


def _upsert_assignments(
    cur: pyodbc.Cursor,
    schedule_id: int,
    shift_date: str,
    shift_type: str,
    raw_json: dict,
) -> None:
    cur.execute("DELETE FROM schedule_assignments WHERE schedule_id = ?", schedule_id)
    rows = _build_assignment_rows(schedule_id, shift_date, shift_type, raw_json)
    if not rows:
        return
    cur.fast_executemany = True
    cur.executemany(
        "INSERT INTO schedule_assignments "
        "(schedule_id, production_date, shift, line, station_op, station_op_code, "
        "operator_no, name) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        rows,
    )


# ── 공통 헬퍼 ─────────────────────────────────────────────────

def _row_to_meta(row) -> dict:
    return {
        "id":            row.id,
        "shift_date":    str(row.shift_date),
        "shift_type":    row.shift_type,
        "slot_time":     row.slot_time,
        "is_line_issue": bool(row.is_line_issue),
        "created_at":    str(row.created_at),
        "updated_at":    str(row.updated_at),
    }


def _row_to_full(row) -> dict:
    meta = _row_to_meta(row)
    try:
        meta["raw_json"] = json.loads(row.raw_json) if row.raw_json else {}
    except (ValueError, TypeError):
        meta["raw_json"] = {}
    try:
        lcl = getattr(row, "line_change_log", None)
        meta["line_change_log"] = json.loads(lcl) if lcl else None
    except (ValueError, TypeError):
        meta["line_change_log"] = None
    return meta


def _find_id(
    cur: pyodbc.Cursor,
    shift_date: str,
    shift_type: str,
    slot_time: str | None,
) -> int | None:
    if slot_time:
        cur.execute(
            "SELECT id FROM schedules "
            "WHERE shift_date=? AND shift_type=? AND slot_time=?",
            shift_date, shift_type, slot_time,
        )
    else:
        cur.execute(
            "SELECT id FROM schedules "
            "WHERE shift_date=? AND shift_type=? AND slot_time IS NULL",
            shift_date, shift_type,
        )
    row = cur.fetchone()
    return int(row.id) if row else None


# ── GET /schedules ────────────────────────────────────────────
@router.get("/", response_model=list[ScheduleMeta])
def list_schedules(
    shift_date: str | None = Query(None, description="YYYY-MM-DD"),
    shift_type: str | None = Query(None, description="Morning | Night"),
    limit:      int = Query(0,  ge=0,  le=10000,
                            description="0 = 전체 (분석 기능 추가 시 페이징 사용)"),
    offset:     int = Query(0,  ge=0),
):
    query = (
        "SELECT id, shift_date, shift_type, slot_time, is_line_issue, "
        "created_at, updated_at FROM schedules"
    )
    where: list[str] = []
    params: list = []
    if shift_date:
        where.append("shift_date = ?")
        params.append(shift_date)
    if shift_type:
        where.append("shift_type = ?")
        params.append(shift_type)
    if where:
        query += " WHERE " + " AND ".join(where)
    query += " ORDER BY shift_date DESC, shift_type, slot_time"

    if limit > 0:
        query += " OFFSET ? ROWS FETCH NEXT ? ROWS ONLY"
        params.extend([offset, limit])

    with db.get_db() as cur:
        cur.execute(query, *params)
        return [_row_to_meta(r) for r in cur.fetchall()]


# ── GET /schedules/{id} ───────────────────────────────────────
@router.get("/{schedule_id}", response_model=ScheduleOut)
def get_schedule(schedule_id: int):
    with db.get_db() as cur:
        cur.execute(f"SELECT {_SCHEDULE_COLS} FROM schedules WHERE id = ?", schedule_id)
        row = cur.fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Schedule not found")
        return _row_to_full(row)


# ── GET /schedules/by-key/lookup ──────────────────────────────
@router.get("/by-key/lookup", response_model=ScheduleOut)
def get_schedule_by_key(
    shift_date: str = Query(...),
    shift_type: str = Query(...),
    slot_time:  str | None = Query(None),
):
    with db.get_db() as cur:
        if slot_time:
            cur.execute(
                f"SELECT {_SCHEDULE_COLS} FROM schedules "
                "WHERE shift_date=? AND shift_type=? AND slot_time=?",
                shift_date, shift_type, slot_time,
            )
        else:
            cur.execute(
                f"SELECT {_SCHEDULE_COLS} FROM schedules "
                "WHERE shift_date=? AND shift_type=? AND slot_time IS NULL",
                shift_date, shift_type,
            )
        row = cur.fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Schedule not found")
        return _row_to_full(row)


# ── POST /schedules ───────────────────────────────────────────
@router.post("/", response_model=ScheduleOut, status_code=201)
def upsert_schedule(body: ScheduleIn):
    """스케줄 저장 (UPSERT) + schedule_assignments 자동 갱신."""
    raw_str = json.dumps(body.raw_json, ensure_ascii=False)
    slot    = body.slot_time or None
    lcl_str = (
        json.dumps(body.line_change_log, ensure_ascii=False)
        if body.line_change_log else None
    )

    with db.get_db() as cur:
        existing_id = _find_id(cur, body.shift_date, body.shift_type, slot)

        if existing_id is not None:
            sid = existing_id
            cur.execute(
                "UPDATE schedules "
                "SET is_line_issue=?, raw_json=?, line_change_log=?, "
                "updated_at=GETDATE() WHERE id=?",
                int(body.is_line_issue), raw_str, lcl_str, sid,
            )
        else:
            cur.execute(
                "INSERT INTO schedules "
                "(shift_date, shift_type, slot_time, is_line_issue, raw_json, "
                "line_change_log) "
                "OUTPUT INSERTED.id VALUES (?, ?, ?, ?, ?, ?)",
                body.shift_date, body.shift_type, slot,
                int(body.is_line_issue), raw_str, lcl_str,
            )
            sid = fetch_inserted_id(cur)

        _upsert_assignments(cur, sid, body.shift_date, body.shift_type, body.raw_json)

        cur.execute(f"SELECT {_SCHEDULE_COLS} FROM schedules WHERE id = ?", sid)
        return _row_to_full(cur.fetchone())


# ── DELETE /schedules/{id} ────────────────────────────────────
@router.delete("/{schedule_id}", status_code=204)
def delete_schedule(schedule_id: int):
    with db.get_db() as cur:
        cur.execute("SELECT 1 FROM schedules WHERE id = ?", schedule_id)
        if not cur.fetchone():
            raise HTTPException(status_code=404, detail="Schedule not found")
        cur.execute("DELETE FROM schedules WHERE id = ?", schedule_id)


# ── DELETE /schedules/by-key/remove ──────────────────────────
@router.delete("/by-key/remove", status_code=204)
def delete_schedule_by_key(
    shift_date: str = Query(...),
    shift_type: str = Query(...),
    slot_time:  str | None = Query(None),
):
    with db.get_db() as cur:
        if slot_time:
            cur.execute(
                "DELETE FROM schedules "
                "WHERE shift_date=? AND shift_type=? AND slot_time=?",
                shift_date, shift_type, slot_time,
            )
        else:
            cur.execute(
                "DELETE FROM schedules "
                "WHERE shift_date=? AND shift_type=? AND slot_time IS NULL",
                shift_date, shift_type,
            )
