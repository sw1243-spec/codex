"""ShiftScheduler API 클라이언트 (표준 라이브러리만 사용)."""

from __future__ import annotations

import json
import os
import urllib.error
import urllib.parse
import urllib.request
from typing import Any

# 환경변수로 주입 (run.bat에서 설정)
_BASE_URL: str = os.environ.get("SCHEDULER_API_URL", "").rstrip("/")

_TIMEOUT = 5  # 초


class ApiError(Exception):
    def __init__(self, status: int, detail: str):
        super().__init__(f"HTTP {status}: {detail}")
        self.status = status
        self.detail = detail


class ApiClient:
    def __init__(self, base_url: str):
        self._base = base_url.rstrip("/")

    # ── 저수준 요청 ──────────────────────────────────────────────

    def _request(self, method: str, path: str, body: Any = None) -> Any:
        url = self._base + path
        data = json.dumps(body, ensure_ascii=False).encode("utf-8") if body is not None else None
        headers = {"Content-Type": "application/json", "Accept": "application/json"}
        req = urllib.request.Request(url, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=_TIMEOUT) as resp:
                raw = resp.read()
                if raw:
                    return json.loads(raw)
                return None
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")
            raise ApiError(exc.code, detail) from exc

    def _get(self, path: str, params: dict | None = None) -> Any:
        if params:
            path = path + "?" + urllib.parse.urlencode(
                {k: v for k, v in params.items() if v is not None}
            )
        return self._request("GET", path)

    def _post(self, path: str, body: Any) -> Any:
        return self._request("POST", path, body)

    def _put(self, path: str, body: Any) -> Any:
        return self._request("PUT", path, body)

    def _delete(self, path: str, params: dict | None = None) -> None:
        if params:
            path = path + "?" + urllib.parse.urlencode(
                {k: v for k, v in params.items() if v is not None}
            )
        self._request("DELETE", path)

    # ── ping ─────────────────────────────────────────────────────

    def ping(self) -> bool:
        try:
            self._get("/health")
            return True
        except Exception:
            return False

    # ── workers ──────────────────────────────────────────────────

    def get_workers(self) -> list[dict]:
        return self._get("/workers/") or []

    def create_worker(self, worker: dict) -> dict:
        return self._post("/workers/", worker)

    def update_worker(self, worker_id: int, worker: dict) -> dict:
        return self._put(f"/workers/{worker_id}", worker)

    def delete_worker(self, worker_id: int) -> None:
        self._delete(f"/workers/{worker_id}")

    # ── supervisors ──────────────────────────────────────────────

    def get_supervisors(self) -> list[dict]:
        return self._get("/supervisors/") or []

    def create_supervisor(self, sup: dict) -> dict:
        return self._post("/supervisors/", sup)

    def update_supervisor(self, sup_id: int, sup: dict) -> dict:
        return self._put(f"/supervisors/{sup_id}", sup)

    def delete_supervisor(self, sup_id: int) -> None:
        self._delete(f"/supervisors/{sup_id}")

    # ── app_settings ─────────────────────────────────────────────

    def get_app_settings(self) -> dict:
        return self._get("/settings/") or {}

    def save_app_settings(self, settings: dict) -> None:
        self._put("/settings/", settings)

    def get_pin_settings(self) -> dict:
        return self._get("/settings/pins") or {}

    def save_pin_settings(self, pins: dict) -> None:
        self._put("/settings/pins", pins)

    # ── schedules ────────────────────────────────────────────────

    def list_schedules(self, shift_date: str | None = None, shift_type: str | None = None) -> list[dict]:
        params = {}
        if shift_date:
            params["shift_date"] = shift_date
        if shift_type:
            params["shift_type"] = shift_type
        return self._get("/schedules/", params=params or None) or []

    def upsert_schedule(self, body: dict) -> dict:
        return self._post("/schedules/", body)

    def get_schedule_by_key(
        self,
        shift_date: str,
        shift_type: str,
        slot_time: str | None = None,
    ) -> dict | None:
        try:
            return self._get(
                "/schedules/by-key/lookup",
                {"shift_date": shift_date, "shift_type": shift_type, "slot_time": slot_time},
            )
        except ApiError as e:
            if e.status == 404:
                return None
            raise

    # ── matrix history ───────────────────────────────────────────

    def create_matrix_snapshot(self, workers: list, supervisors: list) -> dict:
        return self._post("/matrix-history/", {"workers": workers, "supervisors": supervisors})

    def list_matrix_snapshots(self) -> list[dict]:
        return self._get("/matrix-history/") or []

    def get_matrix_snapshot(self, snapshot_id: int) -> dict | None:
        try:
            return self._get(f"/matrix-history/{snapshot_id}")
        except ApiError as e:
            if e.status == 404:
                return None
            raise

    def delete_schedule_by_key(
        self,
        shift_date: str,
        shift_type: str,
        slot_time: str | None = None,
    ) -> None:
        try:
            self._delete(
                "/schedules/by-key/remove",
                {"shift_date": shift_date, "shift_type": shift_type, "slot_time": slot_time},
            )
        except ApiError as e:
            if e.status == 404:
                return
            raise


# ── 싱글턴 ──────────────────────────────────────────────────────

_client: ApiClient | None = None


def get_client() -> ApiClient | None:
    global _client
    if not _BASE_URL:
        return None
    if _client is None:
        _client = ApiClient(_BASE_URL)
    return _client
