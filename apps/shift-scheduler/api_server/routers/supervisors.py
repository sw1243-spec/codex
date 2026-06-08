"""수퍼바이저 CRUD 엔드포인트."""

from __future__ import annotations

from fastapi import APIRouter, HTTPException, Query

import db
from models import SupervisorIn, SupervisorOut
from routers._common import ensure_exists, ensure_unique_name, fetch_inserted_id

router = APIRouter(prefix="/supervisors", tags=["supervisors"])

_VALID_SHIFTS = {"Morning", "Night", "Both"}
_VALID_ROLES = {"site", "quality", "production"}


def _row_to_sup(row) -> dict:
    return {"id": row.id, "name": row.name, "shift": row.shift, "role": row.role}


# ── GET /supervisors ──────────────────────────────────────────
@router.get("/", response_model=list[SupervisorOut])
def list_supervisors(
    role:  str | None = Query(None),
    shift: str | None = Query(None),
):
    query = "SELECT id, name, shift, role FROM supervisors"
    where: list[str] = []
    params: list = []

    if role is not None:
        role = role.lower()
        if role not in _VALID_ROLES:
            raise HTTPException(status_code=400, detail="Invalid role filter")
        where.append("role = ?")
        params.append(role)

    if shift is not None:
        if shift not in _VALID_SHIFTS:
            raise HTTPException(status_code=400, detail="Invalid shift filter")
        # Morning/Night 검색 시 'Both' 도 함께 노출
        where.append("(shift = ? OR shift = 'Both')")
        params.append(shift)

    if where:
        query += " WHERE " + " AND ".join(where)
    query += " ORDER BY name"

    with db.get_db() as cur:
        cur.execute(query, *params)
        return [_row_to_sup(r) for r in cur.fetchall()]


# ── POST /supervisors ─────────────────────────────────────────
@router.post("/", response_model=SupervisorOut, status_code=201)
def create_supervisor(body: SupervisorIn):
    with db.get_db() as cur:
        ensure_unique_name(cur, "supervisors", body.name, "Supervisor")
        cur.execute(
            "INSERT INTO supervisors (name, shift, role) "
            "OUTPUT INSERTED.id VALUES (?, ?, ?)",
            body.name, body.shift, body.role,
        )
        new_id = fetch_inserted_id(cur)
    return {**body.model_dump(), "id": new_id}


# ── PUT /supervisors/{id} ─────────────────────────────────────
@router.put("/{sup_id}", response_model=SupervisorOut)
def update_supervisor(sup_id: int, body: SupervisorIn):
    with db.get_db() as cur:
        ensure_exists(cur, "supervisors", sup_id, "Supervisor")
        ensure_unique_name(cur, "supervisors", body.name, "Supervisor", exclude_id=sup_id)
        cur.execute(
            "UPDATE supervisors SET name=?, shift=?, role=?, updated_at=GETDATE() "
            "WHERE id=?",
            body.name, body.shift, body.role, sup_id,
        )
    return {**body.model_dump(), "id": sup_id}


# ── DELETE /supervisors/{id} ──────────────────────────────────
@router.delete("/{sup_id}", status_code=204)
def delete_supervisor(sup_id: int):
    with db.get_db() as cur:
        ensure_exists(cur, "supervisors", sup_id, "Supervisor")
        cur.execute("DELETE FROM supervisors WHERE id = ?", sup_id)
