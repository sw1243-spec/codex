"""
연결 테스트 스크립트.
실행: python test_connection.py

환경변수가 설정돼 있으면 DB 연결까지 테스트.
"""

from __future__ import annotations

import json
import sys
import urllib.error
import urllib.request

BASE_URL = "http://localhost:8000"


def test_api():
    print(f"=== ShiftScheduler API 연결 테스트 ({BASE_URL}) ===\n")

    # 1) 루트 엔드포인트
    try:
        with urllib.request.urlopen(f"{BASE_URL}/", timeout=5) as r:
            data = json.loads(r.read())
            print(f"[OK] /  → {data}")
    except Exception as e:
        print(f"[FAIL] / → {e}")
        print("서버가 실행 중인지 확인하세요.")
        sys.exit(1)

    # 2) 헬스체크
    try:
        with urllib.request.urlopen(f"{BASE_URL}/health", timeout=5) as r:
            data = json.loads(r.read())
            db_ok = data.get("db", False)
            print(f"[{'OK' if db_ok else 'WARN'}] /health → {data}")
            if not db_ok:
                print("  → DB 연결 실패. DB_SERVER/DB_NAME/DB_USER/DB_PASSWORD 확인 필요")
    except Exception as e:
        print(f"[FAIL] /health → {e}")

    # 3) 워커 목록
    try:
        with urllib.request.urlopen(f"{BASE_URL}/workers/", timeout=5) as r:
            workers = json.loads(r.read())
            print(f"[OK] /workers/ → {len(workers)}명")
    except Exception as e:
        print(f"[FAIL] /workers/ → {e}")

    # 4) 수퍼바이저 목록
    try:
        with urllib.request.urlopen(f"{BASE_URL}/supervisors/", timeout=5) as r:
            sups = json.loads(r.read())
            print(f"[OK] /supervisors/ → {len(sups)}명")
    except Exception as e:
        print(f"[FAIL] /supervisors/ → {e}")

    print("\n=== 테스트 완료 ===")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        BASE_URL = sys.argv[1].rstrip("/")
    test_api()
