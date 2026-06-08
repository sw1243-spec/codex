"""HTTP 요청 유틸리티 (세션 재사용 + 재시도)"""
from typing import Iterable
import time
import requests


DEFAULT_RETRY_STATUSES = (429, 500, 502, 503, 504)


def post_json_with_retry(
    session: requests.Session,
    url: str,
    *,
    headers: dict | None = None,
    params: dict | None = None,
    payload: dict | None = None,
    timeout: int = 45,
    max_retries: int = 2,
    retry_statuses: Iterable[int] = DEFAULT_RETRY_STATUSES,
    backoff_base_sec: float = 0.8,
    logger=None,
    context: str = "request",
) -> requests.Response:
    """POST(JSON) 요청을 재시도 포함으로 실행"""
    retry_status_set = set(retry_statuses)

    for attempt in range(max_retries + 1):
        try:
            response = session.post(
                url,
                headers=headers,
                params=params,
                json=payload,
                timeout=timeout,
            )

            if response.status_code in retry_status_set and attempt < max_retries:
                if logger:
                    logger.warning(
                        f"{context} retry {attempt + 1}/{max_retries} "
                        f"(status={response.status_code})"
                    )
                time.sleep(backoff_base_sec * (2 ** attempt))
                continue

            response.raise_for_status()
            return response

        except requests.RequestException as e:
            if attempt >= max_retries:
                raise
            if logger:
                logger.warning(f"{context} retry {attempt + 1}/{max_retries} due to: {e}")
            time.sleep(backoff_base_sec * (2 ** attempt))

    # 이 지점은 정상적으로 도달하지 않지만 타입 안정성을 위해 예외 처리
    raise requests.RequestException(f"{context} failed after retries")
