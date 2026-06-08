"""
서버 설정 — 환경변수로 주입.

같은 디렉터리의 `.env` 파일이 있으면 자동 로드한다.

Windows 인증 (기본):
    DB_SERVER=localhost
    DB_NAME=ShiftSchedulerDB
    DB_AUTH=windows

SQL Server 인증으로 전환:
    DB_AUTH=sql
    DB_USER=your_sql_user
    DB_PASSWORD=change_me
"""

from __future__ import annotations

import os
from pathlib import Path

try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).resolve().parent / ".env")
except ImportError:
    pass


# ── DB 접속 정보 ──────────────────────────────────────────────
DB_SERVER:   str = os.environ.get("DB_SERVER",   "localhost")
DB_NAME:     str = os.environ.get("DB_NAME",     "ShiftSchedulerDB")
DB_AUTH:     str = os.environ.get("DB_AUTH",     "windows").strip().lower()   # "windows" | "sql"
DB_USER:     str = os.environ.get("DB_USER",     "")
DB_PASSWORD: str = os.environ.get("DB_PASSWORD", "")
DB_DRIVER:   str = os.environ.get("DB_DRIVER",   "ODBC Driver 17 for SQL Server")

# ── 서버 설정 ─────────────────────────────────────────────────
API_KEY: str = os.environ.get("API_KEY", "")
HOST:    str = os.environ.get("HOST",    "127.0.0.1")
PORT:    int = int(os.environ.get("PORT", "8000"))

# ── DB 커넥션 설정 ───────────────────────────────────────────
DB_POOL_TIMEOUT: int = int(os.environ.get("DB_POOL_TIMEOUT", "30"))


def build_connection_string() -> str:
    base = (
        f"DRIVER={{{DB_DRIVER}}};"
        f"SERVER={DB_SERVER};"
        f"DATABASE={DB_NAME};"
        "TrustServerCertificate=yes;"
    )
    if DB_AUTH == "windows":
        return base + "Trusted_Connection=yes;"
    return base + f"UID={DB_USER};PWD={DB_PASSWORD};"
