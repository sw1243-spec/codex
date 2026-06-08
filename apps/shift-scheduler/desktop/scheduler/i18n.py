LANG_OPTIONS = [
    ("ko", "한국어"),
    ("en", "English"),
    ("es", "Español"),
]


TEXT = {
    "app_title": {
        "ko": "생산라인 배치표 스케줄러",
        "en": "Production Line - Shift Scheduler",
        "es": "Planificador de Turnos - Línea de Producción",
    },
    "app_subtitle": {
        "ko": "Production Line · 배치표 관리 시스템",
        "en": "Production Line · Shift Allocation Manager",
        "es": "Línea de Producción · Gestor de Asignación",
    },
    "hero_title": {
        "ko": "제약 없는\n배치 운영",
        "en": "Shift Planning\nWithout Limits",
        "es": "Planificación de Turnos\nSin Límites",
    },
    "today": {"ko": "오늘", "en": "Today", "es": "Hoy"},
    "admin": {"ko": "관리자", "en": "Admin", "es": "Admin"},
    "history": {"ko": "과거 배치표", "en": "History", "es": "Historial"},
    "theme_dark": {"ko": "다크 모드", "en": "Dark Mode", "es": "Modo Oscuro"},
    "theme_light": {"ko": "라이트 모드", "en": "Light Mode", "es": "Modo Claro"},
    "morning_shift": {"ko": "Morning Shift A", "en": "Morning Shift A", "es": "Turno Mañana A"},
    "night_shift": {"ko": "Night Shift B", "en": "Night Shift B", "es": "Turno Noche B"},
    "time_morning": {"ko": "05:00 - 15:30", "en": "05:00 - 15:30", "es": "05:00 - 15:30"},
    "time_night": {"ko": "16:00 - 02:30", "en": "16:00 - 02:30", "es": "16:00 - 02:30"},
    "both": {"ko": "양쪽", "en": "Both", "es": "Ambos"},
    "select": {"ko": "선택", "en": "Select", "es": "Seleccionar"},
    "date_select": {"ko": "날짜 선택", "en": "Select Date", "es": "Seleccionar Fecha"},
    "choose_date": {"ko": "날짜를 선택하세요", "en": "Choose a date", "es": "Elige una fecha"},
    "open_schedule": {"ko": "배치표 열기", "en": "Open Schedule", "es": "Abrir Cuadro"},
    "invalid_date": {
        "ko": "올바른 날짜를 입력해 주세요.",
        "en": "Please enter a valid date.",
        "es": "Ingresa una fecha válida.",
    },
    "error_title": {"ko": "오류", "en": "Error", "es": "Error"},
    "year": {"ko": "Year", "en": "Year", "es": "Año"},
    "month": {"ko": "Month", "en": "Month", "es": "Mes"},
    "day": {"ko": "Day", "en": "Day", "es": "Día"},
    "admin_auth": {"ko": "관리자 인증", "en": "Admin Authentication", "es": "Autenticación Admin"},
    "enter_pin": {
        "ko": "PIN 번호를 입력하세요",
        "en": "Enter PIN code",
        "es": "Ingresa el PIN",
    },
    "wrong_pin": {
        "ko": "잘못된 PIN입니다. 다시 시도하세요.",
        "en": "Incorrect PIN. Please try again.",
        "es": "PIN incorrecto. Inténtalo de nuevo.",
    },
    "pin_lock_message": {
        "ko": "시도 횟수 초과. {time} 후 다시 시도하세요.",
        "en": "Too many attempts. Retry in {time}.",
        "es": "Demasiados intentos. Reintenta en {time}.",
    },
    "clear": {"ko": "비우기", "en": "Clear", "es": "Vaciar"},
    "clear_all": {"ko": "전체 비우기", "en": "Clear All", "es": "Vaciar Todo"},
    "clear_confirm": {
        "ko": "모든 셀을 비울까요?",
        "en": "Clear all cells?",
        "es": "¿Vaciar todas las celdas?",
    },
    "save": {"ko": "저장", "en": "Save", "es": "Guardar"},
    "save_close": {"ko": "저장 & 닫기", "en": "Save & Close", "es": "Guardar y Cerrar"},
    "saved_ok": {"ko": "저장 완료", "en": "Saved", "es": "Guardado"},
    "schedule_saved": {"ko": "배치표가 저장되었습니다.", "en": "Schedule has been saved.", "es": "El cuadro se ha guardado."},
    "close": {"ko": "닫기", "en": "Close", "es": "Cerrar"},
    "preview_open": {"ko": "미리보기 / 열기", "en": "Preview / Open", "es": "Vista previa / Abrir"},
    "open_for_edit": {"ko": "수정으로 열기", "en": "Open For Edit", "es": "Abrir para editar"},
    "schedule_history": {"ko": "과거 배치표", "en": "Schedule History", "es": "Historial de Cuadros"},
    "history_empty_hint": {
        "ko": "저장된 배치표 날짜를 선택하세요",
        "en": "Select a date with saved schedule",
        "es": "Selecciona una fecha con cuadro guardado",
    },
    "line_leader": {"ko": "Line Leader", "en": "Line Leader", "es": "Líder de Línea"},
    "supervisor": {"ko": "Supervisor", "en": "Supervisor", "es": "Supervisor"},
    "select_supervisor": {"ko": "선택", "en": "Select", "es": "Seleccionar"},
    "op_rule_hint": {
        "ko": "OP 규칙: 같은 라인에서 최대 2개, 두 번째는 인접 OP만 가능",
        "en": "OP rule: same line only, max 2 OPs, second must be adjacent",
        "es": "Regla OP: misma línea, máx 2 OP, el segundo debe ser adyacente",
    },
    "lev_label": {"ko": "LEV :", "en": "LEV :", "es": "LEV :"},
    "lev_training": {"ko": "1 - In Training", "en": "1 - In Training", "es": "1 - En entrenamiento"},
    "lev_basic": {"ko": "2 - Basic", "en": "2 - Basic", "es": "2 - Básico"},
    "lev_moderate": {"ko": "3 - Moderate", "en": "3 - Moderate", "es": "3 - Intermedio"},
    "lev_trainer": {"ko": "4 - Can Train", "en": "4 - Can Train", "es": "4 - Puede entrenar"},
    "workers_tab": {"ko": "작업자", "en": "Workers", "es": "Trabajadores"},
    "supervisors_tab": {"ko": "슈퍼바이저", "en": "Supervisors", "es": "Supervisores"},
    "lines_tab": {"ko": "라인/OP", "en": "Lines/OP", "es": "Líneas/OP"},
    "ops_tab": {"ko": "매트릭스", "en": "Matrix", "es": "Matriz"},
    "settings_tab": {"ko": "설정", "en": "Settings", "es": "Configuración"},
    "admin_settings": {"ko": "관리자 설정", "en": "Admin Settings", "es": "Configuración Admin"},
    "registered_workers": {"ko": "등록된 작업자", "en": "Registered Workers", "es": "Trabajadores Registrados"},
    "worker_info": {"ko": "작업자 정보", "en": "Worker Details", "es": "Datos del Trabajador"},
    "name": {"ko": "이름", "en": "Name", "es": "Nombre"},
    "shift": {"ko": "SHIFT", "en": "SHIFT", "es": "TURNO"},
    "assigned_ops_lev": {"ko": "할당 OP# & LEV", "en": "Assigned OP# & LEV", "es": "OP# y LEV asignados"},
    "add": {"ko": "추가", "en": "Add", "es": "Agregar"},
    "edit": {"ko": "수정", "en": "Edit", "es": "Editar"},
    "delete": {"ko": "삭제", "en": "Delete", "es": "Eliminar"},
    "all": {"ko": "전체", "en": "ALL", "es": "TODO"},
    "new_supervisor": {"ko": "새 슈퍼바이저", "en": "New Supervisor", "es": "Nuevo Supervisor"},
    "supervisor_details": {"ko": "슈퍼바이저 정보", "en": "Supervisor Details", "es": "Datos del Supervisor"},
    "column_headers": {"ko": "열 헤더 (라인)", "en": "Column Headers (Lines)", "es": "Encabezados de Columna (Líneas)"},
    "row_headers": {"ko": "행 헤더 (OP)", "en": "Row Headers (OPs)", "es": "Encabezados de Fila (OP)"},
    "new_line_name": {"ko": "새 라인 이름", "en": "New Line Name", "es": "Nuevo nombre de línea"},
    "new_op_name": {"ko": "새 OP 이름", "en": "New OP Name", "es": "Nuevo nombre OP"},
    "edit_selected": {"ko": "선택 항목 수정", "en": "Edit Selected", "es": "Editar seleccionado"},
    "add_line": {"ko": "라인 추가", "en": "Add Line", "es": "Agregar Línea"},
    "edit_line": {"ko": "라인 수정", "en": "Edit Line", "es": "Editar Línea"},
    "delete_line": {"ko": "라인 삭제", "en": "Delete Line", "es": "Eliminar Línea"},
    "add_op": {"ko": "OP 추가", "en": "Add OP", "es": "Agregar OP"},
    "edit_op": {"ko": "OP 수정", "en": "Edit OP", "es": "Editar OP"},
    "delete_op": {"ko": "OP 삭제", "en": "Delete OP", "es": "Eliminar OP"},
    "matrix_title": {"ko": "작업자 x OP# 매트릭스", "en": "Worker x OP# Matrix", "es": "Matriz Trabajador x OP#"},
    "admin_pin": {"ko": "관리자 PIN", "en": "Admin PIN", "es": "PIN Admin"},
    "current_pin": {"ko": "현재 PIN", "en": "Current PIN", "es": "PIN Actual"},
    "new_pin": {"ko": "새 PIN", "en": "New PIN", "es": "Nuevo PIN"},
    "confirm_pin": {"ko": "PIN 확인", "en": "Confirm PIN", "es": "Confirmar PIN"},
    "language": {"ko": "언어", "en": "Language", "es": "Idioma"},
    "korean": {"ko": "한국어", "en": "Korean", "es": "Coreano"},
    "english": {"ko": "영어", "en": "English", "es": "Inglés"},
    "spanish": {"ko": "스페인어", "en": "Spanish", "es": "Español"},
    "duplicate": {"ko": "중복", "en": "Duplicate", "es": "Duplicado"},
    "already_exists": {"ko": "'{name}' 은(는) 이미 등록되어 있습니다.", "en": "'{name}' is already registered.", "es": "'{name}' ya está registrado."},
    "validation": {"ko": "검증", "en": "Validation", "es": "Validación"},
    "pin_digits_only": {"ko": "PIN은 숫자만 가능합니다.", "en": "PIN must contain digits only.", "es": "El PIN solo debe contener dígitos."},
    "pin_short": {"ko": "PIN은 최소 4자리여야 합니다.", "en": "PIN must be at least 4 digits.", "es": "El PIN debe tener al menos 4 dígitos."},
    "pin_mismatch": {"ko": "PIN 값이 일치하지 않습니다.", "en": "PIN values do not match.", "es": "Los valores PIN no coinciden."},
    "pin_change_require_both": {
        "ko": "현재 PIN과 새 PIN을 모두 입력해 주세요.",
        "en": "Enter both current PIN and new PIN.",
        "es": "Ingrese el PIN actual y el nuevo PIN.",
    },
    "current_pin_wrong": {
        "ko": "현재 PIN이 올바르지 않습니다.",
        "en": "Current PIN is incorrect.",
        "es": "El PIN actual es incorrecto.",
    },
    "admin_saved": {"ko": "관리자 설정이 저장되었습니다.", "en": "Admin settings were saved.", "es": "La configuración admin se guardó."},
    "reserved": {"ko": "예약 키", "en": "Reserved", "es": "Reservado"},
    "reserved_skill_msg": {
        "ko": "Rework / Damper / Line Leader 는 OP 행으로 추가할 수 없습니다.",
        "en": "Rework / Damper / Line Leader are reserved skills (not OP rows).",
        "es": "Rework / Damper / Line Leader son habilidades reservadas (no filas OP).",
    },
    "no_workers": {"ko": "작업자가 없습니다", "en": "No workers", "es": "No hay trabajadores"},
}


TEXT["schedule_time"] = {"ko": "\uc2dc\uac04", "en": "Time", "es": "Hora"}
TEXT["invalid_schedule_time"] = {
    "ko": "\uc2dc\uac04\uc740 HH:MM \ud615\uc2dd\uc73c\ub85c \uc785\ub825\ud574 \uc8fc\uc138\uc694.",
    "en": "Enter time in HH:MM format.",
    "es": "Ingresa la hora en formato HH:MM.",
}
TEXT["line_issue"] = {"ko": "Line Change", "en": "Line Change", "es": "Cambio de l\u00ednea"}
TEXT["line_issue_create"] = {"ko": "\uc0dd\uc131", "en": "Create", "es": "Crear"}
TEXT["line_issue_select_shift"] = {
    "ko": "\uc2dc\ud504\ud2b8 \uc120\ud0dd",
    "en": "Select Shift",
    "es": "Seleccionar turno",
}
TEXT["line_issue_pick_source"] = {
    "ko": "\uc624\ub298 \uc800\uc7a5\ub41c \uc2ac\ub86f \uc911 \uc6d0\ubcf8 \uc120\ud0dd",
    "en": "Pick source slot from today's saved schedules",
    "es": "Elige un slot origen entre los guardados de hoy",
}
TEXT["line_issue_no_source"] = {
    "ko": "\uc624\ub298 \ud574\ub2f9 \uc2dc\ud504\ud2b8\uc5d0 \ubcf5\uc0ac\ud560 \uc2a4\ucf00\uc904\uc774 \uc5c6\uc2b5\ub2c8\ub2e4.",
    "en": "No schedule exists for today's selected shift.",
    "es": "No hay horario para el turno seleccionado de hoy.",
}
TEXT["line_issue_slot_exists"] = {
    "ko": "\ud604\uc7ac \uc2dc\uac04 \uc2ac\ub86f\uc774 \uc774\ubbf8 \uc874\uc7ac\ud569\ub2c8\ub2e4. (HH:MM \uc911\ubcf5)",
    "en": "A schedule already exists for the current HH:MM slot.",
    "es": "Ya existe un horario para el slot HH:MM actual.",
}
TEXT["line_issue_created"] = {
    "ko": "Line Change \ubcf5\uc0ac\ubcf8\uc744 \uc0dd\uc131\ud588\uc2b5\ub2c8\ub2e4.",
    "en": "Line Change copy has been created.",
    "es": "Se cre\u00f3 la copia de cambio de l\u00ednea.",
}
TEXT["line_issue_tag"] = {"ko": "LC", "en": "LC", "es": "LC"}
TEXT["line_change_move_hint"] = {
    "ko": "Line Change: \uc6d0\ubcf8 \ub77c\uc778 \ud5e4\ub354\ub97c \ub204\ub978 \ub4a4 \uc774\ub3d9\ud560 \ub77c\uc778 \ud5e4\ub354\ub97c \ub204\ub974\uc138\uc694.",
    "en": "Line Change: click a source line header, then click a target line header.",
    "es": "Cambio de l\u00ednea: haz clic en la l\u00ednea origen y luego en la l\u00ednea destino.",
}
TEXT["line_change_move_same"] = {
    "ko": "\uac19\uc740 \ub77c\uc778\uc73c\ub85c\ub294 \uc774\ub3d9\ud560 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4.",
    "en": "Choose a different target line.",
    "es": "Elige una l\u00ednea destino diferente.",
}
TEXT["line_override_invalid"] = {
    "ko": "\uc911\ubcf5 \ubc30\uce58\uac00 \uae30\ubcf8 \uaddc\uce59\uc5d0 \ub9de\uc9c0 \uc54a\uc544 \uccb4\ud06c\ub97c \ud574\uc81c\ud560 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4.",
    "en": "Cannot uncheck while duplicate placements still violate the normal rule.",
    "es": "No se puede desmarcar mientras los duplicados incumplan la regla normal.",
}
TEXT["lev1_needs_supervisor"] = {
    "ko": "Level 1 needs Trainer",
    "en": "Level 1 needs Trainer",
    "es": "Level 1 needs Trainer",
}
TEXT["site_supervisor"] = {"ko": "Site Supervisor", "en": "Site Supervisor", "es": "Supervisor del sitio"}
TEXT["quality_supervisor"] = {
    "ko": "Quality Supervisor",
    "en": "Quality Supervisor",
    "es": "Supervisor de calidad",
}
TEXT["supervisor_role"] = {"ko": "역할 (Role)", "en": "Role", "es": "Rol"}
TEXT["role_site"] = {"ko": "Site", "en": "Site", "es": "Sitio"}
TEXT["role_quality"] = {"ko": "Quality", "en": "Quality", "es": "Calidad"}
TEXT["role_production"] = {"ko": "Production", "en": "Production", "es": "Producción"}
TEXT["production_supervisor"] = {
    "ko": "Production Supervisor",
    "en": "Production Supervisor",
    "es": "Supervisor de producci\u00f3n",
}
TEXT["qc_pin"] = {"ko": "QC PIN", "en": "QC PIN", "es": "PIN QC"}
TEXT["current_qc_pin"] = {"ko": "\ud604\uc7ac QC PIN", "en": "Current QC PIN", "es": "PIN QC actual"}
TEXT["new_qc_pin"] = {"ko": "\uc0c8 QC PIN", "en": "New QC PIN", "es": "Nuevo PIN QC"}
TEXT["qc_auth"] = {"ko": "QC \uc778\uc99d", "en": "QC Authentication", "es": "Autenticaci\u00f3n QC"}
TEXT["enter_qc_pin"] = {"ko": "QC PIN\uc744 \uc785\ub825\ud558\uc138\uc694", "en": "Enter QC PIN", "es": "Ingresa el PIN QC"}
TEXT["qc_pin_required_delete"] = {
    "ko": "\uae30\ub85d \uc0ad\uc81c\ub294 QC PIN \uc778\uc99d\uc774 \ud544\uc694\ud569\ub2c8\ub2e4.",
    "en": "Deleting history requires QC PIN authentication.",
    "es": "Eliminar historial requiere autenticaci\u00f3n QC.",
}
TEXT["history_delete_confirm"] = {
    "ko": "\uc774 \uc800\uc7a5 \uae30\ub85d\uc744 \uc0ad\uc81c\ud560\uae4c\uc694?\n{date} {shift} [{slot}]",
    "en": "Delete this saved schedule?\n{date} {shift} [{slot}]",
    "es": "\u00bfEliminar este horario guardado?\n{date} {shift} [{slot}]",
}
TEXT["history_delete_failed"] = {
    "ko": "\uae30\ub85d \uc0ad\uc81c\uc5d0 \uc2e4\ud328\ud588\uc2b5\ub2c8\ub2e4.",
    "en": "Failed to delete the saved schedule.",
    "es": "No se pudo eliminar el horario guardado.",
}


def normalize_language(value):
    if value in ("ko", "en", "es"):
        return value
    return "ko"


def tr(key, lang, **kwargs):
    lang = normalize_language(lang)
    table = TEXT.get(key, {})
    template = table.get(lang) or table.get("en") or key
    return template.format(**kwargs)


def shift_display(shift_type, lang):
    if shift_type == "Morning":
        return tr("morning_shift", lang)
    if shift_type == "Night":
        return tr("night_shift", lang)
    return tr("both", lang)
