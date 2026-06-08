"""Pydantic 요청/응답 모델."""

from __future__ import annotations

from typing import Any

from pydantic import BaseModel, Field, field_validator

_SHIFT_VALUES = ("Morning", "Night", "Both")
_SCHEDULE_SHIFTS = ("Morning", "Night")
_ROLE_VALUES = ("site", "quality", "production")


# ─────────────────────────── 워커 ────────────────────────────

class WorkerIn(BaseModel):
    name:  str = Field(min_length=1, max_length=100)
    lev:   int = Field(default=1, ge=1, le=4)
    shift: str = Field(default="Morning")
    ops:   dict[str, int] = Field(default_factory=dict)

    @field_validator("name")
    @classmethod
    def strip_name(cls, v: str) -> str:
        v = v.strip()
        if not v:
            raise ValueError("name must not be empty")
        return v

    @field_validator("shift")
    @classmethod
    def validate_shift(cls, v: str) -> str:
        if v not in _SHIFT_VALUES:
            raise ValueError(f"shift must be one of {_SHIFT_VALUES}")
        return v

    @field_validator("ops")
    @classmethod
    def validate_ops(cls, v: dict[str, int]) -> dict[str, int]:
        cleaned: dict[str, int] = {}
        for op_name, level in v.items():
            key = str(op_name).strip()
            if not key:
                continue
            if not (1 <= int(level) <= 4):
                raise ValueError(f"op_level for {key} must be 1-4")
            cleaned[key] = int(level)
        return cleaned


class WorkerOut(WorkerIn):
    id: int


# ────────────────────────── 수퍼바이저 ───────────────────────

class SupervisorIn(BaseModel):
    name:  str = Field(min_length=1, max_length=100)
    shift: str = Field(default="Both")
    role:  str = Field(default="site")

    @field_validator("name")
    @classmethod
    def strip_name(cls, v: str) -> str:
        v = v.strip()
        if not v:
            raise ValueError("name must not be empty")
        return v

    @field_validator("shift")
    @classmethod
    def validate_shift(cls, v: str) -> str:
        if v not in _SHIFT_VALUES:
            raise ValueError(f"shift must be one of {_SHIFT_VALUES}")
        return v

    @field_validator("role")
    @classmethod
    def validate_role(cls, v: str) -> str:
        v = v.lower()
        if v not in _ROLE_VALUES:
            raise ValueError(f"role must be one of {_ROLE_VALUES}")
        return v


class SupervisorOut(SupervisorIn):
    id: int


# ─────────────────────────── 스케줄 ──────────────────────────

class ScheduleIn(BaseModel):
    shift_date:      str                    # "YYYY-MM-DD"
    shift_type:      str                    # "Morning" | "Night"
    slot_time:       str | None = None      # "HH:MM"
    is_line_issue:   bool = False
    raw_json:        dict[str, Any]
    line_change_log: list[Any] | None = None

    @field_validator("shift_type")
    @classmethod
    def validate_shift_type(cls, v: str) -> str:
        if v not in _SCHEDULE_SHIFTS:
            raise ValueError(f"shift_type must be one of {_SCHEDULE_SHIFTS}")
        return v


class ScheduleOut(ScheduleIn):
    id:         int
    created_at: str
    updated_at: str


class ScheduleMeta(BaseModel):
    """목록 조회용 — raw_json 제외."""
    id:            int
    shift_date:    str
    shift_type:    str
    slot_time:     str | None
    is_line_issue: bool
    created_at:    str
    updated_at:    str


# ─────────────────────── 앱 설정 ─────────────────────────────

class AppSettingsIn(BaseModel):
    language: str = Field(default="ko")
    theme:    str = Field(default="dark")
    lines:    list[str] = Field(default_factory=list)
    ops:      list[str] = Field(default_factory=list)


class AppSettingsOut(AppSettingsIn):
    pass


class PinSettings(BaseModel):
    """PIN hash/salt/iterations bundle (admin + qc)."""
    admin_pin_hash:       str | None = None
    admin_pin_salt:       str | None = None
    admin_pin_iterations: int | None = None
    qc_pin_hash:          str | None = None
    qc_pin_salt:          str | None = None
    qc_pin_iterations:    int | None = None


# ──────────────────── 스킬 매트릭스 히스토리 ─────────────────

class MatrixHistoryIn(BaseModel):
    workers:     list[dict[str, Any]]
    supervisors: list[dict[str, Any]]


class MatrixHistoryMeta(BaseModel):
    id:          int
    snapshot_at: str


class MatrixHistoryOut(MatrixHistoryMeta):
    workers:     list[dict[str, Any]]
    supervisors: list[dict[str, Any]]


# ─────────────────────── 공통 ────────────────────────────────

class StatusResponse(BaseModel):
    ok:      bool
    message: str = ""
    db:      bool = False
