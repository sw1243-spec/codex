"""
ShiftScheduler FastAPI 서버
실행: uvicorn main:app --host 127.0.0.1 --port 8000 --reload
"""

from __future__ import annotations

import logging
from contextlib import asynccontextmanager
from typing import AsyncGenerator

import uvicorn
from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import JSONResponse

import config
import db
from models import StatusResponse
from routers import matrix_history, schedules, settings, supervisors, workers

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger("shiftscheduler")


# ── 시작/종료 ──────────────────────────────────────────────────
@asynccontextmanager
async def lifespan(app: FastAPI) -> AsyncGenerator[None, None]:
    logger.info("[Server] 시작 중...")
    if db.check_connection():
        logger.info("[Server] DB 연결 성공")
    else:
        logger.warning("[Server] DB 연결 실패. 요청 처리 시 재시도합니다.")
    yield
    logger.info("[Server] 종료")


# ── FastAPI 앱 인스턴스 ───────────────────────────────────────
app = FastAPI(
    title="ShiftScheduler API",
    version="1.0.0",
    description="Shift Scheduler ↔ SQL Server 브릿지 API",
    lifespan=lifespan,
)

# ── 응답 gzip 압축 (1KB 이상 응답 자동 압축) ──────────────────
app.add_middleware(GZipMiddleware, minimum_size=1024)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://127.0.0.1:8000", "http://localhost:8000"],
    allow_methods=["*"],
    allow_headers=["*"],
)


# ── API Key 인증 미들웨어 (API_KEY 설정 시에만 활성화) ────────
_UNPROTECTED_PREFIXES = ("/health", "/docs", "/openapi", "/redoc", "/")


@app.middleware("http")
async def api_key_middleware(request: Request, call_next):
    if config.API_KEY:
        path = request.url.path
        is_unprotected = (
            path in ("/", "/health")
            or any(path.startswith(p) for p in ("/docs", "/openapi", "/redoc"))
        )
        if not is_unprotected:
            if request.headers.get("X-API-Key", "") != config.API_KEY:
                return JSONResponse(
                    status_code=401, content={"detail": "Invalid API Key"}
                )
    return await call_next(request)


# ── 라우터 등록 ───────────────────────────────────────────────
app.include_router(workers.router)
app.include_router(supervisors.router)
app.include_router(schedules.router)
app.include_router(settings.router)
app.include_router(matrix_history.router)


# ── 헬스체크 ──────────────────────────────────────────────────
@app.get("/health", response_model=StatusResponse, tags=["meta"])
def health():
    ok = db.check_connection()
    return StatusResponse(ok=ok, db=ok, message="ok" if ok else "DB unreachable")


@app.get("/", tags=["meta"])
def root():
    return {"service": "ShiftScheduler API", "docs": "/docs"}


# ── 직접 실행 ─────────────────────────────────────────────────
if __name__ == "__main__":
    uvicorn.run("main:app", host=config.HOST, port=config.PORT, reload=True)
