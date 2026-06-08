"""로깅 유틸리티"""
import logging
import sys
from datetime import datetime


def get_logger(name: str) -> logging.Logger:
    """로거 생성 및 반환

    Args:
        name: 로거 이름 (보통 __name__ 사용)

    Returns:
        logging.Logger: 설정된 로거
    """
    logger = logging.getLogger(name)

    if not logger.handlers:
        logger.setLevel(logging.DEBUG)

        # Windows 콘솔(cp1252 등)에서도 한글 로그가 깨지지 않도록 UTF-8로 고정
        try:
            if hasattr(sys.stdout, "reconfigure"):
                sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

        # 포맷터
        formatter = logging.Formatter(
            fmt="[%(asctime)s] %(name)s - %(levelname)s - %(message)s",
            datefmt="%H:%M:%S"
        )

        # 스트림 핸들러 (콘솔)
        stream_handler = logging.StreamHandler(sys.stdout)
        stream_handler.setLevel(logging.DEBUG)
        stream_handler.setFormatter(formatter)
        logger.addHandler(stream_handler)

    return logger
