import copy
import hashlib
import hmac
import secrets

DEFAULT_ADMIN_PIN = "1234"
DEFAULT_QC_PIN = "1234"
PIN_HASH_ALGO = "sha256"
LEGACY_PIN_ITERATIONS = 240000
PIN_ITERATIONS = 390000
PIN_SALT_BYTES = 16

DEFAULT_DATA = {
    "workers": [],
    "supervisors": [],
    "lines": [
        "Line 1",
        "Line 2",
        "Line 3",
        "Line 4",
        "Line 5",
        "Line 6",
        "Line 7",
        "Line B",
        "Line C",
        "Extra",
    ],
    "ops": [
        "Op 10/20",
        "Op 30/40",
        "Op 50/55",
        "Op 60",
        "Op 70",
        "Op 80",
        "Op 90",
        "Vision",
        "EOL",
        "Stock",
        "Trainee",
    ],
    "language": "en",
    "theme": "dark",
}

SUPERVISOR_SHIFT_VALUES = {"Morning", "Night", "Both"}
SUPERVISOR_ROLE_VALUES = {"site", "quality", "production"}
DEFAULT_SUPERVISOR_ROLE = "site"


def _hash_pin(pin, salt_bytes, iterations=PIN_ITERATIONS):
    pin_text = str(pin).strip()
    digest = hashlib.pbkdf2_hmac(
        PIN_HASH_ALGO,
        pin_text.encode("utf-8"),
        salt_bytes,
        int(iterations),
    )
    return digest.hex()


def _make_pin_record(pin, prefix="admin"):
    salt = secrets.token_bytes(PIN_SALT_BYTES)
    return {
        f"{prefix}_pin_hash": _hash_pin(pin, salt, PIN_ITERATIONS),
        f"{prefix}_pin_salt": salt.hex(),
        f"{prefix}_pin_iterations": PIN_ITERATIONS,
    }


def set_admin_pin(data, pin):
    pin_text = str(pin).strip()
    if not pin_text:
        raise ValueError("PIN must not be empty")
    record = _make_pin_record(pin_text, "admin")
    data["admin_pin_hash"] = record["admin_pin_hash"]
    data["admin_pin_salt"] = record["admin_pin_salt"]
    data["admin_pin_iterations"] = record["admin_pin_iterations"]
    data.pop("admin_pin", None)
    return data


def set_qc_pin(data, pin):
    pin_text = str(pin).strip()
    if not pin_text:
        raise ValueError("PIN must not be empty")
    record = _make_pin_record(pin_text, "qc")
    data["qc_pin_hash"] = record["qc_pin_hash"]
    data["qc_pin_salt"] = record["qc_pin_salt"]
    data["qc_pin_iterations"] = record["qc_pin_iterations"]
    data.pop("qc_pin", None)
    return data


def _verify_stored_pin(data, pin_input, prefix, legacy_key=None):
    if not isinstance(data, dict):
        return False

    pin_text = str(pin_input).strip()
    if not pin_text:
        return False

    pin_hash = data.get(f"{prefix}_pin_hash")
    pin_salt = data.get(f"{prefix}_pin_salt")
    if isinstance(pin_hash, str) and isinstance(pin_salt, str):
        try:
            salt_bytes = bytes.fromhex(pin_salt.strip())
        except ValueError:
            salt_bytes = None
        if salt_bytes:
            try:
                iterations = int(data.get(f"{prefix}_pin_iterations", LEGACY_PIN_ITERATIONS))
            except Exception:
                iterations = LEGACY_PIN_ITERATIONS
            iterations = max(LEGACY_PIN_ITERATIONS, iterations)
            expected = pin_hash.strip().lower()
            actual = _hash_pin(pin_text, salt_bytes, iterations)
            return hmac.compare_digest(actual, expected)

    legacy_pin = str(data.get(legacy_key or f"{prefix}_pin", "")).strip()
    if legacy_pin:
        return hmac.compare_digest(pin_text, legacy_pin)
    return False


def verify_admin_pin(data, pin_input):
    # Legacy fallback supports old plain admin_pin until migration.
    return _verify_stored_pin(data, pin_input, "admin", legacy_key="admin_pin")


def verify_qc_pin(data, pin_input):
    return _verify_stored_pin(data, pin_input, "qc", legacy_key="qc_pin")


# ═══════════════════════════════════════════════════════════════
# API 전용 데이터 액세스 (서버 항상 연결 전제)
# ═══════════════════════════════════════════════════════════════

def _get_api():
    try:
        import api_client
        return api_client.get_client()
    except Exception:
        return None


def _ensure_default_pins(data: dict) -> None:
    if not data.get("admin_pin_hash"):
        set_admin_pin(data, DEFAULT_ADMIN_PIN)
    if not data.get("qc_pin_hash"):
        set_qc_pin(data, DEFAULT_QC_PIN)


def sync_workers_to_api(data: dict) -> bool:
    client = _get_api()
    if client is None or not client.ping():
        return False
    try:
        server_workers = client.get_workers()
        server_by_name = {w["name"]: w for w in server_workers}
        local_workers  = [
            {"name": w.get("name",""), "lev": w.get("lev",1),
             "shift": w.get("shift","Morning"), "ops": w.get("ops",{})}
            for w in data.get("workers", [])
        ]
        local_names = {w["name"] for w in local_workers}
        for w in local_workers:
            if w["name"] in server_by_name:
                client.update_worker(server_by_name[w["name"]]["id"], w)
            else:
                client.create_worker(w)
        for name, sw in server_by_name.items():
            if name not in local_names:
                client.delete_worker(sw["id"])
        return True
    except Exception as e:
        print(f"[API] sync_workers 실패: {e}")
        return False


def sync_supervisors_to_api(data: dict) -> bool:
    client = _get_api()
    if client is None or not client.ping():
        return False
    try:
        server_sups    = client.get_supervisors()
        server_by_name = {s["name"]: s for s in server_sups}
        local_sups     = [
            {"name": s.get("name",""), "shift": s.get("shift","Both"),
             "role": s.get("role", DEFAULT_SUPERVISOR_ROLE)}
            for s in data.get("supervisors", [])
        ]
        local_names = {s["name"] for s in local_sups}
        for s in local_sups:
            if s["name"] in server_by_name:
                client.update_supervisor(server_by_name[s["name"]]["id"], s)
            else:
                client.create_supervisor(s)
        for name, ss in server_by_name.items():
            if name not in local_names:
                client.delete_supervisor(ss["id"])
        return True
    except Exception as e:
        print(f"[API] sync_supervisors 실패: {e}")
        return False


def sync_settings_to_api(data: dict) -> bool:
    client = _get_api()
    if client is None or not client.ping():
        return False
    try:
        client.save_app_settings({
            "language": data.get("language", "ko"),
            "theme":    data.get("theme", "dark"),
            "lines":    data.get("lines", []),
            "ops":      data.get("ops", []),
        })
        return True
    except Exception as e:
        print(f"[API] sync_settings 실패: {e}")
        return False


def save_data_with_api(data: dict, snapshot: bool = False) -> None:
    """API에 workers/supervisors/settings 저장. 실패 시 예외 발생.
    snapshot=True 이면 workers/supervisors 변경 이력도 저장."""
    client = _get_api()
    if client is None:
        raise RuntimeError("API 서버 URL이 설정되지 않았습니다.\nrun.bat으로 실행하고 있는지 확인하세요.")

    # workers 동기화
    server_workers = client.get_workers()
    server_by_name = {w["name"]: w for w in server_workers}
    local_workers  = [
        {"name": w.get("name", ""), "lev": w.get("lev", 1),
         "shift": w.get("shift", "Morning"), "ops": w.get("ops", {})}
        for w in data.get("workers", [])
    ]
    local_names = {w["name"] for w in local_workers}
    for w in local_workers:
        if w["name"] in server_by_name:
            client.update_worker(server_by_name[w["name"]]["id"], w)
        else:
            client.create_worker(w)
    for name, sw in server_by_name.items():
        if name not in local_names:
            client.delete_worker(sw["id"])

    # supervisors 동기화
    server_sups    = client.get_supervisors()
    server_by_name = {s["name"]: s for s in server_sups}
    local_sups     = [
        {"name": s.get("name", ""), "shift": s.get("shift", "Both"),
         "role": s.get("role", DEFAULT_SUPERVISOR_ROLE)}
        for s in data.get("supervisors", [])
    ]
    local_names = {s["name"] for s in local_sups}
    for s in local_sups:
        if s["name"] in server_by_name:
            client.update_supervisor(server_by_name[s["name"]]["id"], s)
        else:
            client.create_supervisor(s)
    for name, ss in server_by_name.items():
        if name not in local_names:
            client.delete_supervisor(ss["id"])

    # settings 저장
    client.save_app_settings({
        "language": data.get("language", "ko"),
        "theme":    data.get("theme", "dark"),
        "lines":    data.get("lines", []),
        "ops":      data.get("ops", []),
    })

    # PIN 저장 (hash/salt/iterations)
    pin_data = {}
    for key in ("admin_pin_hash", "admin_pin_salt", "admin_pin_iterations",
                "qc_pin_hash", "qc_pin_salt", "qc_pin_iterations"):
        if data.get(key):
            pin_data[key] = data[key]
    if pin_data:
        client.save_pin_settings(pin_data)

    # 스킬 매트릭스 히스토리 스냅샷
    if snapshot:
        client.create_matrix_snapshot(
            workers=data.get("workers", []),
            supervisors=data.get("supervisors", []),
        )


def load_data_with_api() -> tuple:
    """Load startup data from the API.

    If the API and DB are reachable but ERP table mappings are not ready, the
    app still opens with default data instead of showing a startup error.
    """
    client = _get_api()
    data = copy.deepcopy(DEFAULT_DATA)
    _ensure_default_pins(data)

    if client is None:
        return data, "api_error"
    if not client.ping():
        return data, "api_error"

    partial = False

    try:
        data["workers"] = client.get_workers()
    except Exception as e:
        partial = True
        print(f"[API] workers load skipped: {e}")

    try:
        data["supervisors"] = client.get_supervisors()
    except Exception as e:
        partial = True
        print(f"[API] supervisors load skipped: {e}")

    try:
        api_settings = client.get_app_settings()
        if api_settings.get("language") in ("ko", "en", "es"):
            data["language"] = api_settings["language"]
        if api_settings.get("theme") in ("dark", "light"):
            data["theme"] = api_settings["theme"]
        if isinstance(api_settings.get("lines"), list) and api_settings["lines"]:
            data["lines"] = api_settings["lines"]
        if isinstance(api_settings.get("ops"), list) and api_settings["ops"]:
            data["ops"] = api_settings["ops"]
    except Exception as e:
        partial = True
        print(f"[API] settings load skipped: {e}")

    try:
        pin_data = client.get_pin_settings()
        for key in ("admin_pin_hash", "admin_pin_salt", "admin_pin_iterations",
                    "qc_pin_hash", "qc_pin_salt", "qc_pin_iterations"):
            if pin_data.get(key):
                data[key] = pin_data[key]
    except Exception as e:
        partial = True
        print(f"[API] PIN settings load skipped: {e}")

    _ensure_default_pins(data)
    return data, "api_partial" if partial else "api"


def _load_data_with_api_legacy() -> tuple:
    """API에서 workers/supervisors/settings 로드.
    성공: (data, 'api'), 실패: (기본 데이터, 'api_error')"""
    client = _get_api()
    if client is None:
        return copy.deepcopy(DEFAULT_DATA), "api_error"
    try:
        api_workers  = client.get_workers()
        api_sups     = client.get_supervisors()
        api_settings = client.get_app_settings()

        data = copy.deepcopy(DEFAULT_DATA)
        data["workers"]     = api_workers
        data["supervisors"] = api_sups
        if api_settings.get("language") in ("ko", "en", "es"):
            data["language"] = api_settings["language"]
        if api_settings.get("theme") in ("dark", "light"):
            data["theme"] = api_settings["theme"]
        if isinstance(api_settings.get("lines"), list) and api_settings["lines"]:
            data["lines"] = api_settings["lines"]
        if isinstance(api_settings.get("ops"), list) and api_settings["ops"]:
            data["ops"] = api_settings["ops"]

        # PIN 복원 (없으면 기본값 1234 세팅)
        try:
            pin_data = client.get_pin_settings()
            for key in ("admin_pin_hash", "admin_pin_salt", "admin_pin_iterations",
                        "qc_pin_hash", "qc_pin_salt", "qc_pin_iterations"):
                if pin_data.get(key):
                    data[key] = pin_data[key]
        except Exception:
            pin_data = {}
        if not data.get("admin_pin_hash"):
            set_admin_pin(data, DEFAULT_ADMIN_PIN)
        if not data.get("qc_pin_hash"):
            set_qc_pin(data, DEFAULT_QC_PIN)

        return data, "api"
    except Exception as e:
        print(f"[API] 데이터 로드 실패: {e}")
        return copy.deepcopy(DEFAULT_DATA), "api_error"
