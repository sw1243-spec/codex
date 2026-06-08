"""앱 설정 (language/theme/lines/ops) + PIN 엔드포인트."""

from __future__ import annotations

import json

import pyodbc
from fastapi import APIRouter

import db
from models import AppSettingsIn, AppSettingsOut, PinSettings

router = APIRouter(prefix="/settings", tags=["settings"])

_SETTINGS_KEY = "app_settings"
_PIN_KEY      = "pin_data"


def _upsert(cur: pyodbc.Cursor, key: str, value_json: str) -> None:
    """app_settings UPSERT (key 단위)."""
    cur.execute("SELECT 1 FROM app_settings WHERE [key] = ?", key)
    if cur.fetchone():
        cur.execute(
            "UPDATE app_settings SET value_json=?, updated_at=GETDATE() "
            "WHERE [key]=?",
            value_json, key,
        )
    else:
        cur.execute(
            "INSERT INTO app_settings ([key], value_json) VALUES (?, ?)",
            key, value_json,
        )


def _load_value(cur: pyodbc.Cursor, key: str) -> dict | None:
    cur.execute("SELECT value_json FROM app_settings WHERE [key] = ?", key)
    row = cur.fetchone()
    if not row:
        return None
    try:
        return json.loads(row.value_json)
    except (ValueError, TypeError):
        return None


# ── 앱 일반 설정 ─────────────────────────────────────────────

@router.get("/", response_model=AppSettingsOut)
def get_settings():
    with db.get_db() as cur:
        data = _load_value(cur, _SETTINGS_KEY)
        if data is None:
            return AppSettingsOut()
        return AppSettingsOut(**data)


@router.put("/", response_model=AppSettingsOut)
def save_settings(body: AppSettingsIn):
    payload = json.dumps(body.model_dump(), ensure_ascii=False)
    with db.get_db() as cur:
        _upsert(cur, _SETTINGS_KEY, payload)
    return body


# ── PIN (hash/salt/iterations) ────────────────────────────────

@router.get("/pins", response_model=PinSettings)
def get_pins() -> PinSettings:
    with db.get_db() as cur:
        data = _load_value(cur, _PIN_KEY)
        if data is None:
            return PinSettings()
        return PinSettings(**data)


@router.put("/pins", response_model=PinSettings)
def save_pins(body: PinSettings) -> PinSettings:
    payload = json.dumps(body.model_dump(exclude_none=True), ensure_ascii=False)
    with db.get_db() as cur:
        _upsert(cur, _PIN_KEY, payload)
    return body
