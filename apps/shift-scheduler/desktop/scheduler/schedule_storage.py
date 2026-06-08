"""스케줄 데이터 액세스 — API 전용 (서버 항상 연결 전제)."""

from __future__ import annotations

import copy
import datetime
import re

LINE_ISSUE_META_KEY = "__LINE_ISSUE_META__"


# ── 슬롯 시간 유틸 ──────────────────────────────────────────────

def current_slot_time() -> str:
    return datetime.datetime.now().strftime("%H:%M")


def normalize_slot_time(value) -> str | None:
    raw = str(value or "").strip()
    if not raw:
        return None

    raw = raw.replace(".", ":").replace("-", ":")
    match = re.fullmatch(r"(\d{1,2}):(\d{2})", raw)
    if match:
        hour = int(match.group(1))
        minute = int(match.group(2))
        if 0 <= hour <= 23 and 0 <= minute <= 59:
            return f"{hour:02d}:{minute:02d}"
        return None

    digits = re.sub(r"\D", "", raw)
    if len(digits) != 4:
        return None
    hour = int(digits[:2])
    minute = int(digits[2:])
    if 0 <= hour <= 23 and 0 <= minute <= 59:
        return f"{hour:02d}:{minute:02d}"
    return None


def slot_token(slot_time: str | None) -> str | None:
    normalized = normalize_slot_time(slot_time)
    if not normalized:
        return None
    return normalized.replace(":", "")


# ── 라인이슈 메타 ──────────────────────────────────────────────

def get_line_issue_meta(schedule):
    if not isinstance(schedule, dict):
        return None
    raw = schedule.get(LINE_ISSUE_META_KEY)
    if not isinstance(raw, dict):
        return None
    if not bool(raw.get("is_line_issue")):
        return None
    return copy.deepcopy(raw)


# ── API 클라이언트 ─────────────────────────────────────────────

def _get_api():
    try:
        import api_client
        return api_client.get_client()
    except Exception:
        return None


# ── 스케줄 목록 ────────────────────────────────────────────────

def get_schedule_index_with_api() -> dict:
    """API에서 스케줄 목록 → {date: [entry, ...]} 형태로 반환."""
    client = _get_api()
    if client is None:
        return {}
    try:
        rows = client.list_schedules()
    except Exception as e:
        print(f"[API] 스케줄 목록 로드 실패: {e}")
        return {}

    result: dict = {}
    for row in rows:
        try:
            date_obj = datetime.date.fromisoformat(str(row["shift_date"]))
        except Exception:
            continue
        slot_time = row.get("slot_time") or None
        entry = {
            "date":          date_obj,
            "shift":         row["shift_type"],
            "slot_time":     slot_time,
            "slot_token":    slot_time.replace(":", "") if slot_time else None,
            "is_legacy":     slot_time is None,
            "id":            row.get("id"),
            "is_line_issue": bool(row.get("is_line_issue")),
        }
        result.setdefault(date_obj, []).append(entry)
    return result


def list_schedule_entries_with_api(date_obj=None, shift_type=None) -> list:
    """API에서 스케줄 목록 (날짜/시프트 필터) → entry list 반환."""
    client = _get_api()
    if client is None:
        return []
    try:
        rows = client.list_schedules(
            shift_date=date_obj.isoformat() if date_obj else None,
            shift_type=shift_type,
        )
    except Exception as e:
        print(f"[API] 스케줄 목록 로드 실패: {e}")
        return []

    entries = []
    for row in rows:
        try:
            row_date = datetime.date.fromisoformat(str(row["shift_date"]))
        except Exception:
            continue
        slot_time = row.get("slot_time") or None
        entries.append({
            "date":          row_date,
            "shift":         row["shift_type"],
            "slot_time":     slot_time,
            "slot_token":    slot_time.replace(":", "") if slot_time else None,
            "is_legacy":     slot_time is None,
            "id":            row.get("id"),
            "is_line_issue": bool(row.get("is_line_issue")),
        })

    def _sort_key(entry):
        shift_order = 0 if entry["shift"] == "Morning" else 1
        slot_order = entry["slot_time"] or "99:99"
        return (entry["date"], shift_order, slot_order)

    return sorted(entries, key=_sort_key)


def schedule_exists_with_api(shift_type, date_obj, slot_time=None) -> bool:
    """API에서 해당 슬롯의 스케줄 존재 여부 확인."""
    client = _get_api()
    if client is None:
        return False
    try:
        result = client.get_schedule_by_key(
            shift_date=date_obj.isoformat(),
            shift_type=shift_type,
            slot_time=slot_time,
        )
        return result is not None
    except Exception:
        return False


# ── 스케줄 CRUD ────────────────────────────────────────────────

def save_schedule_with_api(shift_type, date_obj, schedule, slot_time=None, line_change_log=None) -> None:
    """API에 스케줄 저장. 실패 시 예외 발생 (호출부에서 팝업 처리)."""
    client = _get_api()
    if client is None:
        raise RuntimeError("API 서버 URL이 설정되지 않았습니다.\nrun.bat으로 실행하고 있는지 확인하세요.")
    meta = get_line_issue_meta(schedule)
    payload: dict = {
        "shift_date":    date_obj.isoformat(),
        "shift_type":    shift_type,
        "slot_time":     slot_time,
        "is_line_issue": bool(meta),
        "raw_json":      schedule,
    }
    if line_change_log is not None:
        payload["line_change_log"] = line_change_log
    client.upsert_schedule(payload)


def load_schedule_with_api(shift_type, date_obj, slot_time=None) -> tuple:
    """API에서 스케줄 로드. 실패 시 ({}, 'api_error') 반환."""
    client = _get_api()
    if client is None:
        return {}, "api_error"
    if not client.ping():
        return {}, "api_error"
    try:
        result = client.get_schedule_by_key(
            shift_date=date_obj.isoformat(),
            shift_type=shift_type,
            slot_time=slot_time,
        )
        if result is not None:
            return result.get("raw_json", {}), "api"
        return {}, "api"
    except Exception as e:
        print(f"[API] schedule load skipped: {e}")
        return {}, "api_partial"
        print(f"[API] schedule 로드 실패: {e}")
        return {}, "api_error"


def delete_schedule_with_api(shift_type, date_obj, slot_time=None) -> None:
    """API에서 스케줄 삭제. 실패 시 예외 발생 (호출부에서 팝업 처리)."""
    client = _get_api()
    if client is None:
        raise RuntimeError("API 서버 URL이 설정되지 않았습니다.\nrun.bat으로 실행하고 있는지 확인하세요.")
    client.delete_schedule_by_key(
        shift_date=date_obj.isoformat(),
        shift_type=shift_type,
        slot_time=slot_time,
    )


# ── 라인이슈 스케줄 복사 ────────────────────────────────────────

def make_line_issue_schedule_copy_with_api(shift_type, date_obj, source_slot_time, target_slot_time) -> dict:
    """API: 소스 스케줄 로드 → meta 추가 → 타겟 슬롯으로 새로 저장.
    반환: 추가된 라인이슈 메타 dict."""
    source_slot = normalize_slot_time(source_slot_time)
    target_slot = normalize_slot_time(target_slot_time)
    if target_slot is None:
        raise ValueError("target slot must be HH:MM")

    client = _get_api()
    if client is None:
        raise RuntimeError("API 서버 URL이 설정되지 않았습니다.")

    source = client.get_schedule_by_key(
        shift_date=date_obj.isoformat(),
        shift_type=shift_type,
        slot_time=source_slot,
    )
    if source is None:
        raise FileNotFoundError(f"source schedule not found: {date_obj} {shift_type} {source_slot}")

    if schedule_exists_with_api(shift_type, date_obj, slot_time=target_slot):
        raise FileExistsError(f"target slot already exists: {target_slot}")

    source_raw = source.get("raw_json") or {}
    copied = copy.deepcopy(source_raw if isinstance(source_raw, dict) else {})
    parent_meta = get_line_issue_meta(copied)
    created_at = datetime.datetime.now().isoformat(timespec="seconds")
    new_meta = {
        "is_line_issue": True,
        "source_shift": str(shift_type),
        "source_date": date_obj.isoformat(),
        "source_slot_time": source_slot or "",
        "created_at": created_at,
        "copied_from_line_issue": bool(parent_meta),
    }
    copied[LINE_ISSUE_META_KEY] = new_meta

    client.upsert_schedule({
        "shift_date":    date_obj.isoformat(),
        "shift_type":    shift_type,
        "slot_time":     target_slot,
        "is_line_issue": True,
        "raw_json":      copied,
    })
    return copy.deepcopy(new_meta)
