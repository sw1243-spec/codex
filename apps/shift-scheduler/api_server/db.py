"""
pyodbc 스레드-로컬 연결 관리.

FastAPI는 동기 라우터를 ThreadPoolExecutor에서 실행하므로 스레드별로
하나의 커넥션을 캐시한다. 커넥션이 끊겼을 때(서버 재시작, 네트워크 단절)
자동으로 재연결하여 다음 요청에서 깨진 커넥션을 재사용하지 않도록 한다.
"""

from __future__ import annotations

import logging
import threading
from contextlib import contextmanager
from typing import Generator

import pyodbc

import config

logger = logging.getLogger(__name__)

_local = threading.local()
_db_available: bool = False
_availability_lock = threading.Lock()


# pyodbc 에서 "끊어진 커넥션" 으로 분류할 SQLSTATE prefix
_DEAD_CONNECTION_PREFIXES: tuple[str, ...] = ("08", "HYT00", "HYT01")


def _new_connection() -> pyodbc.Connection:
    conn = pyodbc.connect(
        config.build_connection_string(),
        timeout=config.DB_POOL_TIMEOUT,
    )
    conn.setdecoding(pyodbc.SQL_CHAR,  encoding="utf-8")
    conn.setdecoding(pyodbc.SQL_WCHAR, encoding="utf-8")
    conn.setencoding(encoding="utf-8")
    return conn


def _get_thread_conn() -> pyodbc.Connection:
    """스레드-로컬 커넥션을 반환. 없거나 끊겼으면 재연결."""
    conn: pyodbc.Connection | None = getattr(_local, "conn", None)
    if conn is not None:
        try:
            conn.cursor().execute("SELECT 1").fetchone()
            return conn
        except pyodbc.Error:
            logger.warning("[DB] 스레드 커넥션이 끊겨 재연결합니다.")
            try:
                conn.close()
            except Exception:
                pass
            _local.conn = None

    conn = _new_connection()
    _local.conn = conn
    return conn


def _is_dead_connection_error(exc: pyodbc.Error) -> bool:
    args = getattr(exc, "args", ())
    if not args:
        return False
    sqlstate = str(args[0])
    return any(sqlstate.startswith(p) for p in _DEAD_CONNECTION_PREFIXES)


@contextmanager
def get_db() -> Generator[pyodbc.Cursor, None, None]:
    """스레드-로컬 커넥션에서 커서를 빌려주는 컨텍스트 매니저."""
    conn = _get_thread_conn()
    cursor = conn.cursor()
    try:
        yield cursor
        conn.commit()
    except pyodbc.Error as exc:
        try:
            conn.rollback()
        except Exception:
            pass
        if _is_dead_connection_error(exc):
            # 다음 요청에서 새 커넥션을 만들도록 캐시 비움
            try:
                conn.close()
            except Exception:
                pass
            _local.conn = None
        raise
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        try:
            cursor.close()
        except Exception:
            pass


def check_connection() -> bool:
    """DB 연결 가능 여부 확인 (서버 시작 시 / 헬스체크용)."""
    global _db_available
    try:
        with get_db() as cur:
            cur.execute("SELECT 1")
        with _availability_lock:
            _db_available = True
    except Exception as exc:
        logger.error("[DB] 연결 실패: %s", exc)
        with _availability_lock:
            _db_available = False
    return _db_available


def is_db_available() -> bool:
    with _availability_lock:
        return _db_available
