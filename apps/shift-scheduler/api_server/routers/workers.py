"""ì›Œì»¤ CRUD ì—”ë“œí¬ì¸íŠ¸."""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from typing import Any

from fastapi import APIRouter, HTTPException, Request

import config
import db
from models import WorkerIn, WorkerOut
from routers._common import fetch_inserted_id

router = APIRouter(prefix="/workers", tags=["workers"])

_IDENT_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_@$#]*$")
_VALID_SHIFTS = {"Morning", "Night", "Both"}
_LOCAL_DEBUG_HOSTS = {"127.0.0.1", "::1", "localhost"}


def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


def _env_bool(name: str, default: bool = False) -> bool:
    value = _env(name, "1" if default else "0").lower()
    return value in {"1", "true", "yes", "y", "on"}


def _quote_name(name: str) -> str:
    parts = [p.strip() for p in name.split(".") if p.strip()]
    if not parts:
        raise RuntimeError("Empty SQL identifier in worker mapping")
    for part in parts:
        if not _IDENT_RE.fullmatch(part):
            raise RuntimeError(f"Unsafe SQL identifier in worker mapping: {name}")
    return ".".join(f"[{part}]" for part in parts)


def _sql_literal(value: str) -> str:
    return "N'" + value.replace("'", "''") + "'"


def _default_level() -> int:
    try:
        return max(1, min(4, int(_env("WORKER_DEFAULT_LEVEL", "1"))))
    except ValueError:
        return 1


def _default_shift() -> str:
    value = _env("WORKER_DEFAULT_SHIFT", "Morning")
    return value if value in _VALID_SHIFTS else "Morning"


def _normalize_level(value: Any) -> int:
    try:
        return max(1, min(4, int(value)))
    except (TypeError, ValueError):
        return _default_level()


def _csv_values(name: str, default: str) -> set[str]:
    return {v.strip().lower() for v in _env(name, default).split(",") if v.strip()}


def _normalize_shift(value: Any) -> str:
    text = str(value or "").strip()
    if text in _VALID_SHIFTS:
        return text
    lowered = text.lower()
    if lowered in _csv_values("WORKER_SHIFT_MORNING_VALUES", "morning,m,1,day"):
        return "Morning"
    if lowered in _csv_values("WORKER_SHIFT_NIGHT_VALUES", "night,n,2"):
        return "Night"
    if lowered in _csv_values("WORKER_SHIFT_BOTH_VALUES", "both,b,3,all"):
        return "Both"
    return _default_shift()


@dataclass(frozen=True)
class WorkerMapping:
    workers_table: str
    worker_id_col: str
    worker_name_col: str
    worker_level_col: str
    worker_shift_col: str
    worker_where: str
    ops_table: str
    ops_worker_id_col: str
    ops_name_col: str
    ops_level_col: str
    read_only: bool

    @property
    def has_level_col(self) -> bool:
        return bool(self.worker_level_col)

    @property
    def has_shift_col(self) -> bool:
        return bool(self.worker_shift_col)

    @property
    def has_ops_table(self) -> bool:
        return bool(self.ops_table)


def _mapped_name(env_name: str, default: str) -> str:
    raw_value = os.environ.get(env_name)
    value = default if raw_value is None else raw_value.strip()
    if value.lower() in {"", "-", "none", "null"}:
        return ""
    return _quote_name(value) if value else ""


def _mapping() -> WorkerMapping:
    return WorkerMapping(
        workers_table=_mapped_name("WORKERS_TABLE", "workers"),
        worker_id_col=_mapped_name("WORKER_ID_COL", "id"),
        worker_name_col=_mapped_name("WORKER_NAME_COL", "name"),
        worker_level_col=_mapped_name("WORKER_LEVEL_COL", "lev"),
        worker_shift_col=_mapped_name("WORKER_SHIFT_COL", "shift"),
        worker_where=_env("WORKERS_WHERE"),
        ops_table=_mapped_name("WORKER_OPS_TABLE", "worker_ops"),
        ops_worker_id_col=_mapped_name("WORKER_OPS_WORKER_ID_COL", "worker_id"),
        ops_name_col=_mapped_name("WORKER_OPS_NAME_COL", "op_name"),
        ops_level_col=_mapped_name("WORKER_OPS_LEVEL_COL", "op_level"),
        read_only=_env_bool("WORKERS_READ_ONLY", False),
    )


def _level_expr(m: WorkerMapping) -> str:
    if m.has_level_col:
        return f"w.{m.worker_level_col}"
    return f"CAST({_default_level()} AS TINYINT)"


def _shift_expr(m: WorkerMapping) -> str:
    if m.has_shift_col:
        return f"w.{m.worker_shift_col}"
    return _sql_literal(_default_shift())


def _where_clause(m: WorkerMapping, prefix: str = "WHERE") -> str:
    return f" {prefix} {m.worker_where}" if m.worker_where else ""


def _readonly_guard(m: WorkerMapping) -> None:
    if m.read_only:
        raise HTTPException(
            status_code=405,
            detail="Worker master data is read-only in ERP mapping mode",
        )


def _debug_allowed(request: Request) -> bool:
    if _env_bool("ENABLE_DEBUG_ENDPOINTS", False):
        return True
    client_host = request.client.host if request.client else ""
    return client_host in _LOCAL_DEBUG_HOSTS


def _worker_select_sql(m: WorkerMapping, where_by_id: bool = False) -> str:
    select = (
        f"SELECT w.{m.worker_id_col} AS id, "
        f"w.{m.worker_name_col} AS name, "
        f"{_level_expr(m)} AS lev, "
        f"{_shift_expr(m)} AS shift"
    )
    if m.has_ops_table:
        select += (
            f", o.{m.ops_name_col} AS op_name, "
            f"o.{m.ops_level_col} AS op_level "
            f"FROM {m.workers_table} w "
            f"LEFT JOIN {m.ops_table} o ON o.{m.ops_worker_id_col} = w.{m.worker_id_col}"
        )
    else:
        select += (
            ", CAST(NULL AS NVARCHAR(100)) AS op_name, "
            "CAST(NULL AS TINYINT) AS op_level "
            f"FROM {m.workers_table} w"
        )
    if where_by_id:
        base_where = f"w.{m.worker_id_col} = ?"
        if m.worker_where:
            return f"{select} WHERE {base_where} AND ({m.worker_where})"
        return f"{select} WHERE {base_where}"
    return f"{select}{_where_clause(m)} ORDER BY w.{m.worker_name_col}, w.{m.worker_id_col}"


def _row_to_worker(row: Any) -> dict:
    return {
        "id": int(row.id),
        "name": str(row.name or "").strip(),
        "lev": _normalize_level(row.lev),
        "shift": _normalize_shift(row.shift),
        "ops": {},
    }


def _insert_ops(cur, m: WorkerMapping, worker_id: int, ops: dict[str, int]) -> None:
    if not ops or not m.has_ops_table:
        return
    cur.fast_executemany = True
    cur.executemany(
        f"INSERT INTO {m.ops_table} "
        f"({m.ops_worker_id_col}, {m.ops_name_col}, {m.ops_level_col}) "
        "VALUES (?, ?, ?)",
        [(worker_id, op_name, op_level) for op_name, op_level in ops.items()],
    )


def _ensure_worker_exists(cur, m: WorkerMapping, worker_id: int) -> None:
    cur.execute(
        f"SELECT 1 FROM {m.workers_table} w "
        f"WHERE w.{m.worker_id_col} = ?"
        + (f" AND ({m.worker_where})" if m.worker_where else ""),
        worker_id,
    )
    if not cur.fetchone():
        raise HTTPException(status_code=404, detail="Worker not found")


def _ensure_unique_worker_name(
    cur,
    m: WorkerMapping,
    name: str,
    exclude_id: int | None = None,
) -> None:
    sql = (
        f"SELECT 1 FROM {m.workers_table} w "
        f"WHERE w.{m.worker_name_col} = ?"
    )
    params: list[Any] = [name]
    if exclude_id is not None:
        sql += f" AND w.{m.worker_id_col} <> ?"
        params.append(exclude_id)
    if m.worker_where:
        sql += f" AND ({m.worker_where})"
    cur.execute(sql, *params)
    if cur.fetchone():
        raise HTTPException(status_code=409, detail="Worker name already exists")


@router.get("/debug/mapping")
def debug_worker_mapping(request: Request, check: bool = False):
    if not _debug_allowed(request):
        raise HTTPException(status_code=404, detail="Not found")

    m = _mapping()
    sql = _worker_select_sql(m)
    payload: dict[str, Any] = {
        "db": {
            "server": config.DB_SERVER,
            "database": config.DB_NAME,
            "auth": config.DB_AUTH,
            "driver": config.DB_DRIVER,
        },
        "mapping": {
            "workers_table": m.workers_table,
            "worker_id_col": m.worker_id_col,
            "worker_name_col": m.worker_name_col,
            "worker_level_col": m.worker_level_col,
            "worker_shift_col": m.worker_shift_col,
            "worker_where": m.worker_where,
            "ops_table": m.ops_table,
            "ops_worker_id_col": m.ops_worker_id_col,
            "ops_name_col": m.ops_name_col,
            "ops_level_col": m.ops_level_col,
            "read_only": m.read_only,
            "default_level": _default_level(),
            "default_shift": _default_shift(),
        },
        "sql": {
            "list_workers": sql,
            "get_worker_by_id": _worker_select_sql(m, where_by_id=True),
        },
        "check": {
            "requested": check,
        },
    }

    if check:
        try:
            with db.get_db() as cur:
                cur.execute(sql)
                rows = cur.fetchmany(5)
            payload["check"] = {
                "requested": True,
                "ok": True,
                "sample_row_count": len(rows),
            }
        except Exception as exc:
            payload["check"] = {
                "requested": True,
                "ok": False,
                "error_type": type(exc).__name__,
                "error": str(exc),
            }

    return payload


# â”€â”€ GET /workers â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
@router.get("/", response_model=list[WorkerOut])
def list_workers():
    """Load workers and optional operation skill levels."""
    m = _mapping()
    with db.get_db() as cur:
        cur.execute(_worker_select_sql(m))
        workers: dict[int, dict] = {}
        for row in cur.fetchall():
            worker_id = int(row.id)
            w = workers.get(worker_id)
            if w is None:
                w = _row_to_worker(row)
                workers[worker_id] = w
            if row.op_name is not None:
                w["ops"][str(row.op_name)] = _normalize_level(row.op_level)
        return list(workers.values())


# â”€â”€ GET /workers/{id} â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
@router.get("/{worker_id}", response_model=WorkerOut)
def get_worker(worker_id: int):
    m = _mapping()
    with db.get_db() as cur:
        cur.execute(_worker_select_sql(m, where_by_id=True), worker_id)
        rows = cur.fetchall()
        if not rows:
            raise HTTPException(status_code=404, detail="Worker not found")
        worker = _row_to_worker(rows[0])
        for row in rows:
            if row.op_name is not None:
                worker["ops"][str(row.op_name)] = _normalize_level(row.op_level)
        return worker


# â”€â”€ POST /workers â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
@router.post("/", response_model=WorkerOut, status_code=201)
def create_worker(body: WorkerIn):
    m = _mapping()
    _readonly_guard(m)
    with db.get_db() as cur:
        _ensure_unique_worker_name(cur, m, body.name)
        cols = [m.worker_name_col]
        vals: list[Any] = [body.name]
        if m.has_level_col:
            cols.append(m.worker_level_col)
            vals.append(body.lev)
        if m.has_shift_col:
            cols.append(m.worker_shift_col)
            vals.append(body.shift)
        placeholders = ", ".join("?" for _ in cols)
        cur.execute(
            f"INSERT INTO {m.workers_table} ({', '.join(cols)}) "
            f"OUTPUT INSERTED.{m.worker_id_col} VALUES ({placeholders})",
            *vals,
        )
        new_id = fetch_inserted_id(cur)
        _insert_ops(cur, m, new_id, body.ops)
    return {**body.model_dump(), "id": new_id}


# â”€â”€ PUT /workers/{id} â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
@router.put("/{worker_id}", response_model=WorkerOut)
def update_worker(worker_id: int, body: WorkerIn):
    m = _mapping()
    _readonly_guard(m)
    with db.get_db() as cur:
        _ensure_worker_exists(cur, m, worker_id)
        _ensure_unique_worker_name(cur, m, body.name, exclude_id=worker_id)
        assignments = [f"{m.worker_name_col}=?"]
        vals: list[Any] = [body.name]
        if m.has_level_col:
            assignments.append(f"{m.worker_level_col}=?")
            vals.append(body.lev)
        if m.has_shift_col:
            assignments.append(f"{m.worker_shift_col}=?")
            vals.append(body.shift)
        vals.append(worker_id)
        cur.execute(
            f"UPDATE {m.workers_table} SET {', '.join(assignments)} "
            f"WHERE {m.worker_id_col}=?",
            *vals,
        )
        if m.has_ops_table:
            cur.execute(
                f"DELETE FROM {m.ops_table} WHERE {m.ops_worker_id_col} = ?",
                worker_id,
            )
            _insert_ops(cur, m, worker_id, body.ops)
    return {**body.model_dump(), "id": worker_id}


# â”€â”€ DELETE /workers/{id} â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
@router.delete("/{worker_id}", status_code=204)
def delete_worker(worker_id: int):
    m = _mapping()
    _readonly_guard(m)
    with db.get_db() as cur:
        _ensure_worker_exists(cur, m, worker_id)
        cur.execute(
            f"DELETE FROM {m.workers_table} WHERE {m.worker_id_col} = ?",
            worker_id,
        )

