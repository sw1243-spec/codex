try:
    import tkinter as tk
    from tkinter import messagebox
except ModuleNotFoundError:
    print("[TK ERROR] tkinter module is not available in this Python.")
    print("Install/repair Python with Tcl/Tk support, then run again.")
    raise SystemExit(1)

from custom_chrome import apply_custom_chrome
from data_store import load_data_with_api
from popup import popup_ok, popup_ask
from font_theme import apply_named_fonts, default_display_family, default_semibold_family, default_text_family
from i18n import shift_display, tr
from schedule_storage import (
    current_slot_time, normalize_slot_time,
    get_line_issue_meta, LINE_ISSUE_META_KEY,
    schedule_exists_with_api, save_schedule_with_api, load_schedule_with_api, delete_schedule_with_api,
)
from ui_kit import RoundedButton, RoundedPanel

THEME_PALETTES = {
    "dark": {
        "BG_APP": "#0a0c0f",
        "BG_SHELL": "#111418",
        "BG_PANEL": "#171b22",
        "BG_PANEL_ALT": "#20262f",
        "BORDER": "#323a46",
        "TEXT_PRIMARY": "#f2f4f7",
        "TEXT_MUTED": "#a4aebc",
        "ACCENT_MORNING": "#c8a26f",
        "ACCENT_NIGHT": "#93a4ba",
        "ACCENT_OK": "#74b597",
        "ACCENT_DANGER": "#c9777d",
        "NAV_BG": "#151a21",
    },
    "light": {
        "BG_APP": "#eceff3",
        "BG_SHELL": "#f6f8fb",
        "BG_PANEL": "#ffffff",
        "BG_PANEL_ALT": "#e7ebf0",
        "BORDER": "#cfd6df",
        "TEXT_PRIMARY": "#1d2530",
        "TEXT_MUTED": "#616d7d",
        "ACCENT_MORNING": "#b98b53",
        "ACCENT_NIGHT": "#6f859f",
        "ACCENT_OK": "#3a9273",
        "ACCENT_DANGER": "#b95d67",
        "NAV_BG": "#f8fafc",
    },
}
DEFAULT_THEME_MODE = "dark"


def _apply_theme(mode):
    palette = THEME_PALETTES.get(mode, THEME_PALETTES[DEFAULT_THEME_MODE])
    globals().update(palette)
    return mode if mode in THEME_PALETTES else DEFAULT_THEME_MODE


BG_APP = "#0a0c0f"
BG_SHELL = "#111418"
BG_PANEL = "#171b22"
BG_PANEL_ALT = "#20262f"
BORDER = "#323a46"
TEXT_PRIMARY = "#f2f4f7"
TEXT_MUTED = "#a4aebc"
ACCENT_MORNING = "#c8a26f"
ACCENT_NIGHT = "#93a4ba"
ACCENT_OK = "#74b597"
ACCENT_DANGER = "#c9777d"
NAV_BG = "#151a21"

FONT_HERO = ("Segoe UI", 16, "bold")
FONT_SECTION = ("Segoe UI", 11, "bold")
FONT_UI = ("Segoe UI", 10)
FONT_UI_SM = ("Segoe UI", 9)
FONT_UI_SB = ("Segoe UI", 10, "bold")
FONT_TABLE_HDR = ("Segoe UI", 10, "bold")

TABLE_HDR_BG = "#3a4455"
TABLE_HDR_FG = "#eef2f7"
TABLE_OP_BG = "#2f3846"
TABLE_OP_FG = "#c7cfdb"
TABLE_CORNER_BG = "#2b3341"
TABLE_SPECIAL_HDR_BG = "#4a4f45"
TABLE_SPECIAL_HDR_FG = "#e8ecdf"
TABLE_SPECIAL_CELL_BG = "#2a313d"
TABLE_SPECIAL_DIVIDER_PADX = 9

LEV_COLORS = {
    1: "#e19aa4",
    2: "#d8b483",
    3: "#8fbfa6",
    4: "#8fbfa6",
}
LEV_BG = {
    1: "#3a2b32",
    2: "#3b3327",
    3: "#2a3a34",
    4: "#2a3a34",
}
SUP_BG_EMPTY = "#3a4350"
SUP_BG_FILLED = "#4a5565"
SUP_FG = "#edf1f6"

_apply_theme(DEFAULT_THEME_MODE)


def _apply_fonts(widget):
    global FONT_HERO, FONT_SECTION, FONT_UI, FONT_UI_SM, FONT_UI_SB, FONT_TABLE_HDR
    apply_named_fonts(widget)
    display_family = default_display_family(widget)
    text_family = default_text_family(widget)
    semibold_family = default_semibold_family(widget)
    FONT_HERO = (display_family, 16, "bold")
    FONT_SECTION = (semibold_family, 11, "bold")
    FONT_UI = (text_family, 10)
    FONT_UI_SM = (text_family, 9)
    FONT_UI_SB = (semibold_family, 10, "bold")
    FONT_TABLE_HDR = (semibold_family, 10, "bold")


def _apply_table_palette(mode):
    global TABLE_HDR_BG, TABLE_HDR_FG, TABLE_OP_BG, TABLE_OP_FG
    global TABLE_CORNER_BG, TABLE_SPECIAL_HDR_BG, TABLE_SPECIAL_HDR_FG, TABLE_SPECIAL_CELL_BG
    global SUP_BG_EMPTY, SUP_BG_FILLED, SUP_FG
    if mode == "light":
        TABLE_HDR_BG = "#d7dde6"
        TABLE_HDR_FG = "#273343"
        TABLE_OP_BG = "#e5eaf1"
        TABLE_OP_FG = "#425064"
        TABLE_CORNER_BG = "#cfd6e0"
        TABLE_SPECIAL_HDR_BG = "#d7ddd2"
        TABLE_SPECIAL_HDR_FG = "#38483a"
        TABLE_SPECIAL_CELL_BG = "#edf1f6"
        SUP_BG_EMPTY = "#d9dfe8"
        SUP_BG_FILLED = "#c8d1dd"
        SUP_FG = "#3f4e62"
    else:
        TABLE_HDR_BG = "#3a4455"
        TABLE_HDR_FG = "#eef2f7"
        TABLE_OP_BG = "#2f3846"
        TABLE_OP_FG = "#c7cfdb"
        TABLE_CORNER_BG = "#2b3341"
        TABLE_SPECIAL_HDR_BG = "#4a4f45"
        TABLE_SPECIAL_HDR_FG = "#e8ecdf"
        TABLE_SPECIAL_CELL_BG = "#2a313d"
        SUP_BG_EMPTY = "#3a4350"
        SUP_BG_FILLED = "#4a5565"
        SUP_FG = "#edf1f6"

SPECIAL_LINE_NAMES = {"rework", "damper"}
LINE_LEADER_SKILL = "Line Leader"
LINE_LEADER_ROW_KEY = "__LINE_LEADER__"
SHIFT_SUPERVISOR_KEY = "__SHIFT_SUPERVISOR__|__HEADER__"
LINE_OVERRIDE_META_KEY = "__LINE_OVERRIDE_LINES__|__HEADER__"
SUPERVISOR_SLOTS = (
    ("quality", "quality_supervisor"),
    ("production_1", "production_supervisor"),
    ("production_2", "production_supervisor"),
)
SUPERVISOR_SLOT_KEYS = {
    "quality": "__QUALITY_SUPERVISOR__|__HEADER__",
    "production_1": "__PRODUCTION_SUPERVISOR_1__|__HEADER__",
    "production_2": "__PRODUCTION_SUPERVISOR_2__|__HEADER__",
}
SUPERVISOR_SLOT_KEY_SET = set(SUPERVISOR_SLOT_KEYS.values())
# 슬롯별 admin role 필터
SUPERVISOR_SLOT_ROLES = {
    "quality": "quality",
    "production_1": "production",
    "production_2": "production",
}
# 코너 셀 = Site Supervisor (corner 의 self.shift_supervisor 가 site 역할)
CORNER_SUPERVISOR_ROLE = "site"
LINE_CHANGE_ACCENT = "#ff7f6f"


def _is_special_line(line_name):
    return str(line_name).strip().lower() in SPECIAL_LINE_NAMES


def _is_primary_line_column(line_name):
    return str(line_name).strip().lower().startswith("line ")


def _normalize_cell_name(value):
    return "".join(ch for ch in str(value or "").strip().lower() if ch.isalnum())


def _is_line5_eol_cell(row_name, line_name):
    return _normalize_cell_name(row_name) == "eol" and _normalize_cell_name(line_name) == "line5"


def _is_line_leader_row(row_name):
    return str(row_name) == LINE_LEADER_ROW_KEY


def _worker_skill_level(worker, skill_name):
    ops = worker.get("ops", {})
    if not isinstance(ops, dict):
        return None
    if skill_name in ops:
        try:
            lv = int(ops.get(skill_name))
        except Exception:
            return None
        return max(1, min(4, lv))
    target = str(skill_name).strip().lower()
    for key, value in ops.items():
        if str(key).strip().lower() != target:
            continue
        try:
            lv = int(value)
        except Exception:
            return None
        return max(1, min(4, lv))
    return None


def _worker_has_skill(worker, skill_name):
    return _worker_skill_level(worker, skill_name) is not None


class WorkerDropdown(tk.Toplevel):
    def __init__(self, parent, workers, current_name, cell_widget, callback, lang, skill_name):
        super().__init__(parent)
        self.callback = callback
        self.lang = lang
        self.skill_name = skill_name
        self.overrideredirect(True)
        self.configure(bg=BORDER)

        x = cell_widget.winfo_rootx()
        y = cell_widget.winfo_rooty() + cell_widget.winfo_height()
        w = max(cell_widget.winfo_width(), 220)
        self.geometry(f"{w}x1+{x}+{y}")

        inner = tk.Frame(self, bg=BG_PANEL_ALT, pady=2)
        inner.pack(fill="both", expand=True, padx=1, pady=1)

        self.search_var = tk.StringVar()
        self.search_var.trace("w", lambda *a: self._filter(workers))

        sf = tk.Frame(inner, bg=BORDER, pady=1, padx=1)
        sf.pack(fill="x", padx=4, pady=(4, 2))
        tk.Entry(
            sf,
            textvariable=self.search_var,
            font=FONT_UI_SM,
            bg=BG_PANEL,
            fg=TEXT_PRIMARY,
            insertbackground=TEXT_PRIMARY,
            relief="flat",
        ).pack(fill="x", ipady=4, ipadx=4)

        lf = tk.Frame(inner, bg=BG_PANEL_ALT)
        lf.pack(fill="both", expand=True, padx=4, pady=(2, 4))
        self.lb = tk.Listbox(
            lf,
            font=FONT_UI,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            selectbackground=ACCENT_NIGHT,
            selectforeground=BG_APP,
            relief="flat",
            borderwidth=0,
            activestyle="none",
            height=9,
        )
        sb = tk.Scrollbar(lf, command=self.lb.yview)
        self.lb.config(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.lb.pack(fill="both", expand=True)
        self.lb.bind("<ButtonRelease-1>", lambda e: self._select())
        self.lb.bind("<Return>", lambda e: self._select())

        tk.Button(
            inner,
            text=f"X  {tr('clear', self.lang)}",
            font=FONT_UI_SM,
            bg=ACCENT_DANGER,
            fg=BG_APP,
            relief="flat",
            cursor="hand2",
            pady=3,
            command=self._clear,
        ).pack(fill="x", padx=4, pady=(0, 4))

        self._fill(workers, current_name)

        self.update_idletasks()
        h_needed = min(len(workers) + 2, 9) * 22 + 96
        # Keep popup inside the schedule window viewport; open upward near bottom.
        parent_left = parent.winfo_rootx()
        parent_top = parent.winfo_rooty()
        parent_right = parent_left + parent.winfo_width()
        parent_bottom = parent_top + parent.winfo_height()

        margin = 6
        x = max(parent_left + margin, min(x, max(parent_left + margin, parent_right - w - margin)))

        y_below = cell_widget.winfo_rooty() + cell_widget.winfo_height()
        y_above = cell_widget.winfo_rooty() - h_needed
        if y_below + h_needed <= parent_bottom - margin:
            y = y_below
        else:
            y = max(parent_top + margin, y_above)

        self.geometry(f"{w}x{h_needed}+{x}+{y}")

        self.focus_set()
        self.bind("<FocusOut>", lambda e: self._close_if_unfocused())

    def _fill(self, workers, current_name=""):
        self.lb.delete(0, "end")
        self._display = []
        for worker in workers:
            lev = _worker_skill_level(worker, self.skill_name)
            if lev is None:
                lev = worker.get("lev", 1)
            self.lb.insert("end", f"  {worker['name']}  [L{lev}]")
            self.lb.itemconfig("end", fg=LEV_COLORS.get(lev, TEXT_PRIMARY))
            self._display.append(worker)
            if worker["name"] == current_name:
                self.lb.select_set("end")

    def _filter(self, workers):
        text = self.search_var.get().lower()
        filtered = [w for w in workers if text in w["name"].lower()]
        self._fill(filtered)

    def _select(self):
        sel = self.lb.curselection()
        if not sel:
            return
        self.callback(self._display[sel[0]])
        self.destroy()

    def _clear(self):
        self.callback(None)
        self.destroy()

    def _close_if_unfocused(self):
        try:
            if self.focus_get() is None:
                self.destroy()
        except Exception:
            self.destroy()


class ScheduleCell(tk.Frame):
    def __init__(self, parent, row_key, col_key, schedule_window, base_bg=BG_PANEL_ALT):
        super().__init__(
            parent,
            bg=base_bg,
            highlightthickness=1,
            highlightbackground=BORDER,
            width=112,
            height=44,
            cursor="hand2",
        )
        self.pack_propagate(False)
        self.row_key = row_key
        self.col_key = col_key
        self.schedule_window = schedule_window
        self.base_bg = base_bg
        self.worker = None
        self.extra_worker = None
        self.supervisor = None

        self.canvas = tk.Canvas(
            self,
            bg=base_bg,
            highlightthickness=0,
            bd=0,
            relief="flat",
        )
        self.canvas.pack(fill="both", expand=True)

        self.bind("<Button-1>", self._on_click)
        self.canvas.bind("<Button-1>", self._on_click)
        self.bind("<Configure>", lambda _e: self._render())
        self._render()

    def _skill_name(self):
        if _is_line_leader_row(self.row_key):
            return LINE_LEADER_SKILL
        if _is_special_line(self.col_key):
            return self.col_key
        return self.row_key

    def _worker_level(self):
        if not self.worker:
            return None
        lev = _worker_skill_level(self.worker, self._skill_name())
        if lev is None:
            lev = self.worker.get("lev", 1)
        return max(1, min(4, int(lev)))

    def _extra_worker_level(self):
        if not self.extra_worker:
            return None
        lev = _worker_skill_level(self.extra_worker, self._skill_name())
        if lev is None:
            lev = self.extra_worker.get("lev", 1)
        return max(1, min(4, int(lev)))

    def _supports_extra_worker(self):
        return _is_line5_eol_cell(self.row_key, self.col_key)

    def _supports_supervisor(self):
        return (not _is_line_leader_row(self.row_key)) and (not self._supports_extra_worker())

    def _format_name(self, name, limit):
        value = str(name or "").strip()
        if len(value) <= limit:
            return value
        return value[: max(1, limit - 1)] + "…"

    def _render(self):
        self.canvas.delete("all")
        w = max(8, self.winfo_width())
        h = max(8, self.winfo_height())

        if not self.worker:
            self.canvas.configure(bg=self.base_bg)
            self.configure(bg=self.base_bg)
            return

        lev = self._worker_level() or 1
        worker_bg = LEV_BG.get(lev, BG_PANEL_ALT)
        worker_fg = LEV_COLORS.get(lev, TEXT_PRIMARY)
        self.canvas.configure(bg=worker_bg)
        self.configure(bg=worker_bg)

        if self.extra_worker:
            self.supervisor = None
            extra_lev = self._extra_worker_level() or 1
            extra_bg = LEV_BG.get(extra_lev, BG_PANEL_ALT)
            extra_fg = LEV_COLORS.get(extra_lev, TEXT_PRIMARY)
            mid = max(1, w // 2)
            self.canvas.create_rectangle(0, 0, mid, h, fill=worker_bg, outline=worker_bg)
            self.canvas.create_rectangle(mid, 0, w, h, fill=extra_bg, outline=extra_bg)
            self.canvas.create_line(mid, 0, mid, h, fill=BORDER, width=1)
            self.canvas.create_text(
                mid // 2,
                h // 2,
                text=self._format_name(self.worker.get("name", ""), max(4, mid // 9)),
                font=(FONT_UI_SB[0], 8, "bold"),
                fill=worker_fg,
                anchor="c",
            )
            self.canvas.create_text(
                mid + (w - mid) // 2,
                h // 2,
                text=self._format_name(self.extra_worker.get("name", ""), max(4, (w - mid) // 9)),
                font=(FONT_UI_SB[0], 8, "bold"),
                fill=extra_fg,
                anchor="c",
            )
            return

        split_mode = self._supports_supervisor() and lev == 1
        if not split_mode:
            self.supervisor = None
            self.canvas.create_rectangle(0, 0, w, h, fill=worker_bg, outline=worker_bg)
            self.canvas.create_text(
                w // 2,
                h // 2,
                text=self._format_name(self.worker.get("name", ""), max(6, w // 9)),
                font=FONT_UI_SB,
                fill=worker_fg,
                anchor="c",
            )
            return

        sup_bg = SUP_BG_FILLED if self.supervisor else SUP_BG_EMPTY
        self.canvas.create_polygon(0, 0, w, 0, 0, h, fill=worker_bg, outline=worker_bg)
        self.canvas.create_polygon(w, 0, w, h, 0, h, fill=sup_bg, outline=sup_bg)
        self.canvas.create_line(w, 0, 0, h, fill=BORDER, width=1)

        self.canvas.create_text(
            6,
            6,
            text=self._format_name(self.worker.get("name", ""), max(4, w // 11)),
            font=(FONT_UI_SB[0], 9, "bold"),
            fill=worker_fg,
            anchor="nw",
        )
        select_label = tr("select_supervisor", self.schedule_window.lang)
        sup_text = f"S: {self.supervisor}" if self.supervisor else f"S: {select_label}"
        self.canvas.create_text(
            w - 6,
            h - 6,
            text=self._format_name(sup_text, max(6, w // 10)),
            font=(FONT_UI_SM[0], 8),
            fill=SUP_FG if self.supervisor else TEXT_MUTED,
            anchor="se",
        )

    def is_supervisor_zone(self, x, y):
        lev = self._worker_level()
        if not (self.worker and lev == 1 and self._supports_supervisor()):
            return False
        w = max(1, self.winfo_width())
        h = max(1, self.winfo_height())
        line_y = (-h / float(w)) * x + h
        return y >= line_y

    def set_worker(self, worker):
        prev_name = self.worker.get("name", "") if self.worker else ""
        self.worker = worker
        if worker is None:
            self.extra_worker = None
            self.supervisor = None
        else:
            new_name = worker.get("name", "")
            if new_name != prev_name:
                self.extra_worker = None
                self.supervisor = None
            if (self._worker_level() or 1) != 1:
                self.supervisor = None
        self._render()

    def set_extra_worker(self, worker):
        if not self._supports_extra_worker() or not self.worker:
            self.extra_worker = None
            self._render()
            return
        if worker is None:
            self.extra_worker = None
            self._render()
            return
        primary_name = str(self.worker.get("name", "")).strip().lower()
        extra_name = str(worker.get("name", "")).strip().lower()
        self.extra_worker = None if extra_name == primary_name else worker
        self.supervisor = None
        self._render()

    def set_supervisor(self, supervisor_name):
        if not self.worker:
            self.supervisor = None
            self._render()
            return
        if not self._supports_supervisor() or (self._worker_level() or 1) != 1:
            self.supervisor = None
            self._render()
            return
        name = str(supervisor_name or "").strip()
        self.supervisor = name if name else None
        self._render()

    def _on_click(self, event):
        self.schedule_window.open_dropdown(self, event.x, event.y)


class ScheduleWindow(tk.Toplevel):
    def __init__(self, parent, shift_type, date, lang, slot_time=None):
        super().__init__(parent)
        _apply_fonts(self)
        self.shift_type = shift_type
        self.date = date
        self.lang = lang
        normalized_slot = normalize_slot_time(slot_time) or current_slot_time()
        self.slot_var = tk.StringVar(value=normalized_slot)
        self._loaded_shift_type = shift_type
        self._loaded_slot_time = normalize_slot_time(slot_time)
        self._loaded_slot_exists = bool(
            self._loaded_slot_time and schedule_exists_with_api(shift_type, date, slot_time=self._loaded_slot_time)
        )
        self._slot_time_user_edited = self._loaded_slot_exists
        self.data, _load_src = load_data_with_api()
        self._loaded_schedule, _load_src = load_schedule_with_api(self.shift_type, self.date, slot_time=self._loaded_slot_time)
        if _load_src == "api_partial":
            self.after(200, lambda: popup_ok(
                self, "Schedule Mapping Pending",
                "API server is connected, but the schedule table or ERP mapping is not ready yet.\n\nStarting with an empty schedule.",
                kind="info", theme_mode=getattr(self, "theme_mode", DEFAULT_THEME_MODE),
            ))
        elif _load_src == "api_error":
            self.after(200, lambda: popup_ok(
                self, "Server Error",
                "Failed to load schedule from server.\nStarting with empty schedule.",
                kind="warning", theme_mode=getattr(self, "theme_mode", DEFAULT_THEME_MODE),
            ))
        self.is_line_change = bool(get_line_issue_meta(self._loaded_schedule))
        self._line_change_source_line = None
        theme_mode = str(self.data.get("theme", DEFAULT_THEME_MODE)).strip().lower()
        self.theme_mode = _apply_theme(theme_mode)
        _apply_table_palette(self.theme_mode)
        self.cells = {}
        self._dropdown = None
        self.shift_supervisor = ""
        self.supervisor_header_btn = None
        self.supervisor_slots = {slot_id: "" for slot_id, _ in SUPERVISOR_SLOTS}
        self.supervisor_slot_buttons = {}
        self.line_override_vars = {}
        self.line_header_widgets = {}

        self.workers = [w for w in self.data["workers"] if w.get("shift") in (shift_type, "Both")]

        color = ACCENT_MORNING if shift_type == "Morning" else ACCENT_NIGHT
        title = self._window_title(shift_type, date)
        self.title(title)
        self.configure(bg=BG_APP)
        self.resizable(True, True)

        w, h = 1180, 720
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        self._chrome = apply_custom_chrome(
            self,
            title,
            bg_title=NAV_BG,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=True,
            enable_maximize=True,
            enable_resize=True,
            min_size=(980, 600),
        )

        self._build(color)
        self._load_existing()
        # 라인이슈 스케줄이면 원본 스냅샷 저장 (저장 시 diff 로그용)
        self._li_original_snapshot = None
        if isinstance(self._loaded_schedule, dict) and get_line_issue_meta(self._loaded_schedule):
            self._li_original_snapshot = {
                k: v
                for k, v in self._loaded_schedule.items()
                if k not in (LINE_ISSUE_META_KEY, LINE_OVERRIDE_META_KEY)
            }

    def _normalized_slot_time(self):
        return normalize_slot_time(self.slot_var.get())

    def _display_slot_time(self):
        return self._normalized_slot_time() or ""

    def _window_title(self, shift_type=None, date_obj=None):
        shift_value = shift_type or self.shift_type
        target_date = date_obj or self.date
        slot_time = self._display_slot_time()
        base = f"{shift_display(shift_value, self.lang)} | {target_date.strftime('%Y-%m-%d')}"
        return f"{base} | {slot_time}" if slot_time else base

    def _header_title(self, shift_type=None, date_obj=None):
        shift_value = shift_type or self.shift_type
        target_date = date_obj or self.date
        slot_time = self._display_slot_time()
        base = f"{shift_display(shift_value, self.lang)}  |  {target_date.strftime('%Y / %m / %d')}"
        return f"{base}  |  {slot_time}" if slot_time else base

    def _refresh_titles(self):
        color = ACCENT_MORNING if self.shift_type == "Morning" else ACCENT_NIGHT
        title = self._window_title()
        self.title(title)
        self._chrome.set_title(title)
        if hasattr(self, "_header_label"):
            self._header_label.config(text=self._header_title(), fg=color)

    def _mark_slot_time_edited(self, _event=None):
        self._slot_time_user_edited = True

    def _slot_time_for_save(self):
        if not self._slot_time_user_edited:
            self.slot_var.set(current_slot_time())
        return self._normalized_slot_time()

    def _supervisor_slot_label(self, slot_id, label_key):
        value = str(self.supervisor_slots.get(slot_id, "") or "").strip()
        label = tr(label_key, self.lang)
        # 선택된 경우 이름만, 미선택이면 역할 라벨 + 선택 안내
        return value if value else f"{label}\n{tr('select_supervisor', self.lang)}"

    def _supervisor_names_in_use(self, exclude_slot=None, exclude_corner=False):
        """다른 슬롯/코너에 이미 배정된 supervisor 이름 set (소문자)."""
        used = set()
        for sid, _label_key in SUPERVISOR_SLOTS:
            if sid == exclude_slot:
                continue
            name = str(self.supervisor_slots.get(sid, "") or "").strip()
            if name:
                used.add(name.lower())
        if not exclude_corner:
            corner_name = str(self.shift_supervisor or "").strip()
            if corner_name:
                used.add(corner_name.lower())
        return used

    def _update_supervisor_slot_buttons(self):
        for slot_id, label_key in SUPERVISOR_SLOTS:
            button = self.supervisor_slot_buttons.get(slot_id)
            if not button:
                continue
            has_value = bool(str(self.supervisor_slots.get(slot_id, "") or "").strip())
            button.config(
                text=self._supervisor_slot_label(slot_id, label_key),
                fg=TEXT_PRIMARY if has_value else TEXT_MUTED,
            )

    def _clear_supervisor_slot(self, slot_id):
        if not self.supervisor_slots.get(slot_id):
            return
        self.supervisor_slots[slot_id] = ""
        if self._dropdown and self._dropdown.winfo_exists():
            self._dropdown.destroy()
            self._dropdown = None
        self._update_supervisor_slot_buttons()

    def _clear_corner_supervisor(self):
        if not str(self.shift_supervisor or "").strip():
            return
        self.shift_supervisor = ""
        if self._dropdown and self._dropdown.winfo_exists():
            self._dropdown.destroy()
            self._dropdown = None
        self._update_supervisor_header_button()

    def _on_supervisor_slot_click(self, slot_id):
        # 이름 있으면 좌클릭 = 지우기, 비어있으면 = dropdown 열기
        if str(self.supervisor_slots.get(slot_id, "") or "").strip():
            self._clear_supervisor_slot(slot_id)
        else:
            self._open_supervisor_slot_dropdown(slot_id)

    def _on_corner_supervisor_click(self):
        if str(self.shift_supervisor or "").strip():
            self._clear_corner_supervisor()
        else:
            self._open_shift_supervisor_dropdown()

    def _open_supervisor_slot_dropdown(self, slot_id):
        button = self.supervisor_slot_buttons.get(slot_id)
        if not button:
            return
        if self._dropdown and self._dropdown.winfo_exists():
            self._dropdown.destroy()

        role_filter = SUPERVISOR_SLOT_ROLES.get(slot_id)
        options = self._available_shift_supervisors(role_filter=role_filter)
        current = str(self.supervisor_slots.get(slot_id, "") or "").strip()
        # 다른 슬롯/코너 에 이미 쓴 이름은 후보에서 제외 (현재 슬롯 본인은 유지)
        used = self._supervisor_names_in_use(exclude_slot=slot_id)
        options = [o for o in options if str(o.get("name", "")).strip().lower() not in used]
        if not options and not current:
            return

        def on_select(supervisor_item):
            name = supervisor_item.get("name", "") if supervisor_item else ""
            self.supervisor_slots[slot_id] = str(name).strip()
            self._update_supervisor_slot_buttons()
            self._dropdown = None

        self._dropdown = WorkerDropdown(
            self,
            options,
            current,
            button,
            on_select,
            self.lang,
            LINE_LEADER_SKILL,
        )

    def _line_override_active(self, line_name):
        var = self.line_override_vars.get(line_name)
        return bool(var and var.get())

    def _line_has_normal_rule_violations(self, line_name):
        by_worker = {}
        for (op, line), cell in self.cells.items():
            if line != line_name or not cell.worker or not self._is_regular_op_cell(op, line):
                continue
            for worker_obj in (cell.worker, cell.extra_worker):
                if not worker_obj:
                    continue
                name = str(worker_obj.get("name", "")).strip()
                if name:
                    by_worker.setdefault(name, []).append(op)

        ops = self.data.get("ops", [])
        for assigned_ops in by_worker.values():
            if len(assigned_ops) > 2:
                return True
            if len(assigned_ops) == 2:
                try:
                    first = ops.index(assigned_ops[0])
                    second = ops.index(assigned_ops[1])
                except ValueError:
                    return True
                if abs(first - second) != 1:
                    return True
        return False

    def _toggle_line_override(self, line_name):
        var = self.line_override_vars.get(line_name)
        if not var:
            return
        if not var.get() and self._line_has_normal_rule_violations(line_name):
            var.set(True)
            popup_ok(self, tr("validation", self.lang), tr("line_override_invalid", self.lang),
                     kind="warning", theme_mode=self.theme_mode)

    def _is_supervisor_slot_key(self, key):
        return key in SUPERVISOR_SLOT_KEY_SET

    def _is_line_change_schedule(self):
        return bool(self.is_line_change)

    def _update_line_header_styles(self):
        for line, header in self.line_header_widgets.items():
            is_special = _is_special_line(line)
            selected = self._line_change_source_line == line
            bg = LINE_CHANGE_ACCENT if selected else (TABLE_SPECIAL_HDR_BG if is_special else TABLE_HDR_BG)
            fg = BG_APP if selected else (TABLE_SPECIAL_HDR_FG if is_special else TABLE_HDR_FG)
            try:
                header.configure(bg=bg, fg=fg, activebackground=bg, activeforeground=fg)
            except Exception:
                header.configure(bg=bg)

    def _handle_line_header_click(self, line_name):
        if not self._is_line_change_schedule():
            return
        if self._line_change_source_line is None:
            self._line_change_source_line = line_name
            self._update_line_header_styles()
            return
        if self._line_change_source_line == line_name:
            popup_ok(self, tr("validation", self.lang), tr("line_change_move_same", self.lang),
                     kind="warning", theme_mode=self.theme_mode)
            return
        self._move_line_assignments(self._line_change_source_line, line_name)
        self._line_change_source_line = None
        self._update_line_header_styles()

    def _move_line_assignments(self, source_line, target_line):
        row_keys = [op for op in self.data.get("ops", [])]
        row_keys.append(LINE_LEADER_ROW_KEY)
        for op in row_keys:
            source = self.cells.get((op, source_line))
            target = self.cells.get((op, target_line))
            if not source or not target:
                continue
            source_worker, source_extra, source_supervisor = source.worker, source.extra_worker, source.supervisor
            target_worker, target_extra, target_supervisor = target.worker, target.extra_worker, target.supervisor
            target.set_worker(source_worker)
            target.set_extra_worker(source_extra)
            target.set_supervisor(source_supervisor)
            source.set_worker(target_worker)
            source.set_extra_worker(target_extra)
            source.set_supervisor(target_supervisor)

    def _validate_lev1_supervisors(self):
        for cell in self.cells.values():
            if not cell.worker or not cell._supports_supervisor():
                continue
            if (cell._worker_level() or 1) == 1 and not str(cell.supervisor or "").strip():
                return False
        return True

    def _build(self, color):
        self._chrome.set_title(self._window_title())
        for child in self._chrome.content.winfo_children():
            child.destroy()

        shell_card = RoundedPanel(
            self._chrome.content,
            bg_color=BG_SHELL,
            border_color=BORDER,
            border_width=1,
            radius=22,
            padding=14,
        )
        shell_card.pack(fill="both", expand=True, padx=12, pady=12)
        shell = shell_card.content

        hdr = tk.Frame(shell, bg=BG_SHELL)
        hdr.pack(fill="x", padx=8, pady=(4, 0))

        tk.Label(
            hdr,
            text=self._header_title(),
            font=FONT_HERO,
            bg=BG_SHELL,
            fg=color,
        ).pack(side="left")
        self._header_label = hdr.winfo_children()[-1]

        btn_frame = tk.Frame(hdr, bg=BG_SHELL)
        btn_frame.pack(side="right")

        # Shift toggle: switching clears current assignments and updates available workers.
        shift_frame = tk.Frame(hdr, bg=BG_SHELL)
        shift_frame.pack(side="left", padx=(12, 0))
        self._shift_btns = {}
        for label, value, fg_color in [
            (tr("morning_shift", self.lang), "Morning", ACCENT_MORNING),
            (tr("night_shift", self.lang), "Night", ACCENT_NIGHT),
        ]:
            b = RoundedButton(
                shift_frame,
                text=label,
                command=lambda s=value: self._switch_shift(s),
                bg=BG_PANEL_ALT,
                fg=TEXT_PRIMARY,
                font=FONT_UI_SM,
                radius=10,
                padx=10,
                pady=5,
            )
            b.pack(side="left", padx=(0, 6))
            self._shift_btns[value] = (b, fg_color)
        self._update_shift_buttons()

        slot_frame = tk.Frame(hdr, bg=BG_SHELL)
        slot_frame.pack(side="left", padx=(6, 0))
        tk.Label(
            slot_frame,
            text=tr("schedule_time", self.lang),
            font=FONT_UI_SM,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack(side="left", padx=(0, 6))
        slot_shell = tk.Frame(slot_frame, bg=BORDER, padx=1, pady=1)
        slot_shell.pack(side="left")
        self.slot_entry = tk.Entry(
            slot_shell,
            textvariable=self.slot_var,
            font=FONT_UI_SB,
            width=7,
            bg=BG_PANEL,
            fg=TEXT_PRIMARY,
            insertbackground=TEXT_PRIMARY,
            relief="flat",
            bd=0,
            justify="center",
        )
        self.slot_entry.pack(ipady=4, ipadx=4)
        self.slot_entry.bind("<KeyRelease>", self._mark_slot_time_edited)
        self.slot_entry.bind("<FocusOut>", lambda _e: self._refresh_titles())
        self.slot_entry.bind("<Return>", lambda _e: self._refresh_titles())

        RoundedButton(
            btn_frame,
            text=tr("save", self.lang),
            command=self._save,
            bg=ACCENT_OK,
            fg=BG_APP,
            font=FONT_UI_SB,
            radius=11,
            padx=14,
            pady=6,
        ).pack(side="left", padx=(0, 8))
        RoundedButton(
            btn_frame,
            text=tr("clear_all", self.lang),
            command=self._clear_all,
            bg=BG_PANEL_ALT,
            fg=ACCENT_DANGER,
            font=FONT_UI_SB,
            radius=11,
            padx=14,
            pady=6,
        ).pack(side="left")

        tk.Frame(shell, bg=BORDER, height=1).pack(fill="x", padx=8, pady=10)

        legend = tk.Frame(shell, bg=BG_SHELL)
        legend.pack(fill="x", padx=8, pady=(0, 8))
        tk.Label(legend, text=tr("lev_label", self.lang), font=FONT_UI_SM, bg=BG_SHELL, fg=TEXT_MUTED).pack(side="left")
        for lv, label in [
            (1, tr("lev_training", self.lang)),
            (2, tr("lev_basic", self.lang)),
            (3, tr("lev_moderate", self.lang)),
            (4, tr("lev_trainer", self.lang)),
        ]:
            tk.Label(
                legend,
                text=f"  {label}  ",
                font=(FONT_UI_SB[0], 9, "bold"),
                bg=LEV_BG[lv],
                fg=LEV_COLORS[lv],
                padx=6,
                pady=2,
                relief="flat",
            ).pack(side="left", padx=3)
        tk.Label(
            legend,
            text=f"    |    {tr('op_rule_hint', self.lang)}",
            font=FONT_UI_SM,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack(side="left", padx=(8, 0))
        if self._is_line_change_schedule():
            tk.Label(
                legend,
                text=f"    |    {tr('line_change_move_hint', self.lang)}",
                font=FONT_UI_SM,
                bg=BG_SHELL,
                fg=LINE_CHANGE_ACCENT,
            ).pack(side="left", padx=(8, 0))

        supervisor_bar = tk.Frame(shell, bg=BG_SHELL)
        supervisor_bar.pack(fill="x", padx=8, pady=(0, 8))
        self.supervisor_slot_buttons = {}
        for slot_id, label_key in SUPERVISOR_SLOTS:
            button = tk.Button(
                supervisor_bar,
                text=self._supervisor_slot_label(slot_id, label_key),
                font=(FONT_UI_SB[0], 8, "bold"),
                bg=TABLE_CORNER_BG,
                fg=TEXT_MUTED,
                activebackground=TABLE_CORNER_BG,
                activeforeground=TEXT_PRIMARY,
                relief="flat",
                bd=0,
                cursor="hand2",
                width=24,
                justify="center",
                command=lambda sid=slot_id: self._on_supervisor_slot_click(sid),
            )
            button.pack(side="left", padx=(0, 6), ipady=4)
            # 우클릭으로도 즉시 지우기 (혹시 모를 백업)
            button.bind("<Button-3>", lambda _e, sid=slot_id: self._clear_supervisor_slot(sid))
            self.supervisor_slot_buttons[slot_id] = button
        self._update_supervisor_slot_buttons()

        canvas_frame = tk.Frame(shell, bg=BG_SHELL)
        canvas_frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        canvas = tk.Canvas(canvas_frame, bg=BG_SHELL, highlightthickness=0)
        h_scroll = tk.Scrollbar(canvas_frame, orient="horizontal", command=canvas.xview)
        v_scroll = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        canvas.config(xscrollcommand=h_scroll.set, yscrollcommand=v_scroll.set)
        h_scroll.pack(side="bottom", fill="x")
        v_scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self._canvas = canvas
        self.table_frame = tk.Frame(canvas, bg=BG_SHELL)
        self._table_window = canvas.create_window((0, 0), window=self.table_frame, anchor="nw")
        self.table_frame.bind("<Configure>", lambda e: self._sync_table_viewport())
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self._build_table()
        self._sync_table_viewport()

    def _switch_shift(self, new_shift):
        if new_shift == self.shift_type:
            return
        if self._dropdown and self._dropdown.winfo_exists():
            self._dropdown.destroy()
            self._dropdown = None

        self.shift_type = new_shift
        self.workers = [w for w in self.data["workers"] if w.get("shift") in (new_shift, "Both")]
        self._loaded_shift_type = new_shift
        self._loaded_slot_time = None
        self._refresh_titles()
        self._update_shift_buttons()

        # Requirement: when switching shift, reset all assignments.
        for cell in self.cells.values():
            cell.set_worker(None)
        self.shift_supervisor = ""
        self.supervisor_slots = {slot_id: "" for slot_id, _ in SUPERVISOR_SLOTS}
        for var in self.line_override_vars.values():
            var.set(False)
        self._line_change_source_line = None
        self._update_supervisor_header_button()
        self._update_supervisor_slot_buttons()
        self._update_line_header_styles()

    def _update_shift_buttons(self):
        if not hasattr(self, "_shift_btns"):
            return
        for shift_value, (button, accent) in self._shift_btns.items():
            if shift_value == self.shift_type:
                button.set_style(bg=accent, fg=BG_APP)
            else:
                button.set_style(bg=BG_PANEL_ALT, fg=TEXT_PRIMARY)

    def _available_shift_supervisors(self, role_filter=None):
        options = []
        for item in self.data.get("supervisors", []):
            if isinstance(item, dict):
                name = str(item.get("name", "")).strip()
                shift = str(item.get("shift", "Both")).strip()
                role = str(item.get("role", "site")).strip().lower()
            else:
                name = str(item).strip()
                shift = "Both"
                role = "site"
            if not name:
                continue
            if shift not in (self.shift_type, "Both"):
                continue
            if role_filter and role != role_filter:
                continue
            options.append({"name": name, "lev": 4, "ops": {LINE_LEADER_SKILL: 4}})
        return options

    def _update_supervisor_header_button(self):
        if not self.supervisor_header_btn:
            return
        has_value = bool(str(self.shift_supervisor or "").strip())
        name = str(self.shift_supervisor or "").strip()
        title = tr("site_supervisor", self.lang)
        # 선택된 경우 이름만, 미선택이면 라벨 + 선택 안내
        text = name if has_value else f"{title}\n{tr('select_supervisor', self.lang)}"
        self.supervisor_header_btn.config(text=text, fg=TEXT_PRIMARY if has_value else TEXT_MUTED)

    def _open_shift_supervisor_dropdown(self):
        if not self.supervisor_header_btn:
            return
        if self._dropdown and self._dropdown.winfo_exists():
            self._dropdown.destroy()

        options = self._available_shift_supervisors(role_filter=CORNER_SUPERVISOR_ROLE)
        current = str(self.shift_supervisor or "").strip()
        # 다른 슬롯에 이미 쓴 이름 제외 (코너 본인은 유지)
        used = self._supervisor_names_in_use(exclude_corner=True)
        options = [o for o in options if str(o.get("name", "")).strip().lower() not in used]
        if not options and not current:
            return

        def on_select(supervisor_item):
            name = supervisor_item.get("name", "") if supervisor_item else ""
            self.shift_supervisor = str(name).strip()
            self._update_supervisor_header_button()
            self._dropdown = None

        self._dropdown = WorkerDropdown(
            self,
            options,
            current,
            self.supervisor_header_btn,
            on_select,
            self.lang,
            LINE_LEADER_SKILL,
        )

    def _on_canvas_configure(self, _):
        self._sync_table_viewport()

    def _sync_table_viewport(self):
        if not hasattr(self, "_canvas") or not hasattr(self, "_table_window"):
            return
        # 재진입 방지 — itemconfigure/configure 가 또 다른 <Configure> 를 트리거해
        # 무한 재귀로 메인 루프가 굳어 결국 창이 죽는 패턴을 막음.
        if getattr(self, "_syncing_viewport", False):
            return
        self._syncing_viewport = True
        try:
            req_w = self.table_frame.winfo_reqwidth()
            req_h = self.table_frame.winfo_reqheight()
            can_w = self._canvas.winfo_width()
            can_h = self._canvas.winfo_height()
            target_w = max(req_w, can_w)
            target_h = max(req_h, can_h)
            last = getattr(self, "_last_viewport_dims", None)
            if last == (target_w, target_h):
                return
            self._last_viewport_dims = (target_w, target_h)
            self._canvas.itemconfigure(self._table_window, width=target_w, height=target_h)
            self._canvas.configure(scrollregion=(0, 0, target_w, target_h))
        finally:
            self._syncing_viewport = False

    def _build_table(self):
        self.cells = {}
        self.line_override_vars = {}
        self.line_header_widgets = {}
        lines = self.data.get("lines", [])
        ops = self.data.get("ops", [])
        # Line Leader 를 헤더 바로 아래(1행)로, OP 들은 2행부터.
        line_leader_row = 1
        op_start_row = 2
        leader_lines = [line for line in lines if _is_primary_line_column(line) and not _is_special_line(line)]
        leader_line_set = set(leader_lines)
        special_indices = [idx for idx, line in enumerate(lines) if _is_special_line(line)]
        first_special_idx = min(special_indices) if special_indices else None

        for col in range(len(lines) + 1):
            minsize = 122 if col == 0 else 112
            self.table_frame.grid_columnconfigure(col, weight=1, minsize=minsize)
        self.table_frame.grid_rowconfigure(0, weight=0, minsize=44)
        self.table_frame.grid_rowconfigure(line_leader_row, weight=0, minsize=44)
        for row in range(op_start_row, op_start_row + len(ops)):
            self.table_frame.grid_rowconfigure(row, weight=1, minsize=44)

        corner = tk.Frame(
            self.table_frame,
            bg=TABLE_CORNER_BG,
            width=106,
            height=44,
            highlightthickness=1,
            highlightbackground=BORDER,
        )
        corner.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        corner.pack_propagate(False)
        self.supervisor_header_btn = tk.Button(
            corner,
            text=f"{tr('site_supervisor', self.lang)}\n{tr('select_supervisor', self.lang)}",
            font=(FONT_UI_SB[0], 8, "bold"),
            bg=TABLE_CORNER_BG,
            fg=TEXT_MUTED,
            activebackground=TABLE_CORNER_BG,
            activeforeground=TEXT_PRIMARY,
            relief="flat",
            bd=0,
            cursor="hand2",
            command=self._on_corner_supervisor_click,
            justify="center",
        )
        self.supervisor_header_btn.pack(fill="both", expand=True, padx=1, pady=1)
        # 우클릭으로 즉시 지우기
        self.supervisor_header_btn.bind("<Button-3>", lambda _e: self._clear_corner_supervisor())
        self._update_supervisor_header_button()

        for c, line in enumerate(lines):
            is_special = _is_special_line(line)
            left_pad = TABLE_SPECIAL_DIVIDER_PADX if first_special_idx is not None and c == first_special_idx else 1
            header_bg = TABLE_SPECIAL_HDR_BG if is_special else TABLE_HDR_BG
            header_fg = TABLE_SPECIAL_HDR_FG if is_special else TABLE_HDR_FG
            header_cell = tk.Frame(
                self.table_frame,
                bg=header_bg,
                width=12,
                highlightthickness=1,
                highlightbackground=BORDER,
            )
            header_cell.grid(row=0, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1)
            header_cell.grid_columnconfigure(0, weight=1 if is_special else 0)
            header_cell.grid_columnconfigure(1, weight=0 if is_special else 1)
            if not is_special:
                override_var = tk.BooleanVar(value=False)
                self.line_override_vars[line] = override_var
                tk.Checkbutton(
                    header_cell,
                    variable=override_var,
                    command=lambda ln=line: self._toggle_line_override(ln),
                    bg=header_bg,
                    fg=TEXT_PRIMARY,
                    activebackground=header_bg,
                    activeforeground=TEXT_PRIMARY,
                    selectcolor=BG_PANEL_ALT,
                    highlightthickness=0,
                    bd=0,
                    width=2,
                ).grid(row=0, column=0, sticky="w", padx=(2, 0), pady=2)
            header_button = tk.Button(
                header_cell,
                text=line,
                font=FONT_TABLE_HDR,
                bg=header_bg,
                fg=header_fg,
                activebackground=header_bg,
                activeforeground=header_fg,
                relief="flat",
                bd=0,
                cursor="hand2" if self._is_line_change_schedule() else "arrow",
                command=lambda ln=line: self._handle_line_header_click(ln),
            )
            button_column = 0 if is_special else 1
            button_padx = (2, 2) if is_special else (0, 2)
            header_button.grid(row=0, column=button_column, sticky="nsew", padx=button_padx, pady=2, ipady=5)
            self.line_header_widgets[line] = header_button

        tk.Label(
            self.table_frame,
            text=tr("line_leader", self.lang),
            font=FONT_TABLE_HDR,
            bg=TABLE_HDR_BG,
            fg=TABLE_HDR_FG,
            width=13,
            anchor="w",
            padx=8,
            highlightthickness=1,
            highlightbackground=BORDER,
        ).grid(row=line_leader_row, column=0, sticky="nsew", padx=1, pady=1, ipady=7)

        for c, line in enumerate(lines):
            is_special = _is_special_line(line)
            base_bg = TABLE_SPECIAL_CELL_BG if is_special else BG_PANEL_ALT
            left_pad = TABLE_SPECIAL_DIVIDER_PADX if first_special_idx is not None and c == first_special_idx else 1
            if line in leader_line_set:
                cell = ScheduleCell(self.table_frame, LINE_LEADER_ROW_KEY, line, self, base_bg=base_bg)
                cell.grid(row=line_leader_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1)
                self.cells[(LINE_LEADER_ROW_KEY, line)] = cell
            else:
                tk.Frame(
                    self.table_frame,
                    bg=TABLE_SPECIAL_CELL_BG if is_special else BG_PANEL_ALT,
                    width=110,
                    height=44,
                    highlightthickness=1,
                    highlightbackground=BORDER,
                ).grid(row=line_leader_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1)

        for r, op in enumerate(ops):
            tk.Label(
                self.table_frame,
                text=op,
                font=FONT_TABLE_HDR,
                bg=TABLE_OP_BG,
                fg=TABLE_OP_FG,
                width=13,
                anchor="w",
                padx=8,
                highlightthickness=1,
                highlightbackground=BORDER,
            ).grid(row=r + op_start_row, column=0, sticky="nsew", padx=1, pady=1, ipady=7)

            for c, line in enumerate(lines):
                is_special = _is_special_line(line)
                base_bg = TABLE_SPECIAL_CELL_BG if is_special else BG_PANEL_ALT
                left_pad = TABLE_SPECIAL_DIVIDER_PADX if first_special_idx is not None and c == first_special_idx else 1
                cell = ScheduleCell(self.table_frame, op, line, self, base_bg=base_bg)
                cell.grid(row=r + op_start_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1)
                self.cells[(op, line)] = cell

    def open_dropdown(self, cell, click_x=None, click_y=None):
        if self._dropdown and self._dropdown.winfo_exists():
            self._dropdown.destroy()

        if cell._supports_extra_worker() and cell.worker:
            if cell.extra_worker:
                cell.set_worker(None)
                return
            primary_name = str(cell.worker.get("name", "")).strip().lower()
            available_workers = [
                worker
                for worker in self._available_workers_for_cell(cell.row_key, cell.col_key, cell)
                if str(worker.get("name", "")).strip().lower() != primary_name
            ]
            if not available_workers:
                return

            skill_name = cell._skill_name()

            def on_extra_select(worker):
                cell.set_extra_worker(worker)
                self._dropdown = None

            self._dropdown = WorkerDropdown(
                self,
                available_workers,
                "",
                cell,
                on_extra_select,
                self.lang,
                skill_name,
            )
            return

        supervisor_mode = bool(cell.worker and click_x is not None and click_y is not None and cell.is_supervisor_zone(click_x, click_y))
        if supervisor_mode:
            available_supervisors = self._available_supervisors_for_cell(cell)
            if not available_supervisors:
                return
            current_supervisor = cell.supervisor or ""

            def on_supervisor_select(supervisor_item):
                cell.set_supervisor(supervisor_item.get("name", "") if supervisor_item else None)
                self._dropdown = None

            self._dropdown = WorkerDropdown(
                self,
                available_supervisors,
                current_supervisor,
                cell,
                on_supervisor_select,
                self.lang,
                LINE_LEADER_SKILL,
            )
            return

        # Click assigned primary cell again -> clear assignment.
        if cell.worker is not None:
            cell.set_worker(None)
            return

        current = cell.worker["name"] if cell.worker else ""
        target_is_regular = self._is_regular_op_cell(cell.row_key, cell.col_key)
        available_workers = self._available_workers_for_cell(cell.row_key, cell.col_key, cell)
        if not available_workers:
            return

        if _is_line_leader_row(cell.row_key):
            skill_name = LINE_LEADER_SKILL
        elif _is_special_line(cell.col_key):
            skill_name = cell.col_key
        else:
            skill_name = cell.row_key

        def on_select(worker):
            if worker is not None:
                # Keep one-worker-one-assignment for non-OP cells.
                if (not target_is_regular) and (not _is_line_leader_row(cell.row_key)):
                    chosen = worker.get("name", "")
                    for other in self.cells.values():
                        if other is not cell and other.worker and other.worker.get("name", "") == chosen:
                            other.set_worker(None)
            cell.set_worker(worker)
            self._dropdown = None

        self._dropdown = WorkerDropdown(
            self,
            available_workers,
            current,
            cell,
            on_select,
            self.lang,
            skill_name,
        )

    def _available_supervisors_for_cell(self, cell):
        if not cell.worker:
            return []
        if not cell._supports_supervisor() or (cell._worker_level() or 1) != 1:
            return []

        worker_name = str(cell.worker.get("name", "")).strip().lower()
        skill_name = cell._skill_name()
        options = []
        seen = set()

        def add_option(item):
            name = str(item.get("name", "")).strip()
            if not name:
                return
            key = name.lower()
            if key == worker_name or key in seen:
                return
            seen.add(key)
            options.append(item)

        for item in self.data.get("supervisors", []):
            if isinstance(item, dict):
                s_name = str(item.get("name", "")).strip()
                s_shift = str(item.get("shift", "Both")).strip()
            else:
                s_name = str(item).strip()
                s_shift = "Both"
            if not s_name:
                continue
            if s_shift not in (self.shift_type, "Both"):
                continue
            add_option({"name": s_name, "lev": 4, "ops": {LINE_LEADER_SKILL: 4}})

        # Allow workers who are level 4 for the current cell's skill/op.
        for worker in self.workers:
            lev = _worker_skill_level(worker, skill_name)
            if lev != 4:
                continue
            add_option(worker)

        # Also allow explicit line leader candidates.
        for worker in self.workers:
            if _worker_skill_level(worker, LINE_LEADER_SKILL) != 4:
                continue
            add_option(worker)
        return options

    def _assigned_worker_names(self, exclude_cell=None):
        names = set()
        for c in self.cells.values():
            if exclude_cell is not None and c is exclude_cell:
                continue
            if c.worker:
                name = c.worker.get("name", "")
                if name:
                    names.add(name)
            if c.extra_worker:
                name = c.extra_worker.get("name", "")
                if name:
                    names.add(name)
        return names

    def _is_regular_op_cell(self, op_name, line_name):
        return (not _is_line_leader_row(op_name)) and (not _is_special_line(line_name))

    def _adjacent_ops(self, op_name):
        ops = self.data.get("ops", [])
        if op_name not in ops:
            return set()
        idx = ops.index(op_name)
        allowed = set()
        if idx - 1 >= 0:
            allowed.add(ops[idx - 1])
        if idx + 1 < len(ops):
            allowed.add(ops[idx + 1])
        return allowed

    def _worker_assignments(self, worker_name, exclude_cell=None):
        items = []
        target = str(worker_name or "").strip()
        if not target:
            return items
        for (op, line), cell in self.cells.items():
            if exclude_cell is not None and cell is exclude_cell:
                continue
            if cell.worker and str(cell.worker.get("name", "")).strip() == target:
                items.append((op, line, cell))
            if cell.extra_worker and str(cell.extra_worker.get("name", "")).strip() == target:
                items.append((op, line, cell))
        return items

    def _worker_allowed_for_cell(self, worker, op_name, line_name, target_cell=None):
        name = str(worker.get("name", "")).strip()
        if not name:
            return False

        assignments = self._worker_assignments(name, exclude_cell=target_cell)
        line_leader_row = _is_line_leader_row(op_name)
        special_line = _is_special_line(line_name)
        regular_target = self._is_regular_op_cell(op_name, line_name)

        if line_leader_row:
            if not _is_primary_line_column(line_name):
                return False
            if not _worker_has_skill(worker, LINE_LEADER_SKILL):
                return False
            # Allow duplicate placement inside Line Leader row.
            # Keep blocking if already assigned outside Line Leader row.
            for assigned_op, _assigned_line, _ in assignments:
                if not _is_line_leader_row(assigned_op):
                    return False
            return True

        if special_line:
            if not _worker_has_skill(worker, line_name):
                return False
            # Keep single-assignment behavior for special columns.
            return len(assignments) == 0

        if not regular_target:
            return False
        if not _worker_has_skill(worker, op_name):
            return False

        # If worker is used in leader/special cells, block OP assignment.
        for a_op, a_line, _ in assignments:
            if not self._is_regular_op_cell(a_op, a_line):
                return False

        regular = [(a_op, a_line) for a_op, a_line, _ in assignments]
        used_lines = {a_line for _, a_line in regular}
        if used_lines and line_name not in used_lines:
            # Worker may operate on only one line.
            return False

        same_line_ops = [a_op for a_op, a_line in regular if a_line == line_name]
        if op_name in same_line_ops:
            return False
        target_level = _worker_skill_level(worker, op_name) or worker.get("lev", 1)
        try:
            target_level = int(target_level)
        except Exception:
            target_level = 1
        if self._line_override_active(line_name) and target_level >= 3:
            return True
        if len(same_line_ops) >= 2:
            return False
        if len(same_line_ops) == 1:
            base_op = same_line_ops[0]
            if op_name not in self._adjacent_ops(base_op):
                return False
        return True

    def _available_workers_for_cell(self, op_name, line_name, target_cell=None):
        result = []
        for worker in self.workers:
            if self._worker_allowed_for_cell(worker, op_name, line_name, target_cell=target_cell):
                result.append(worker)
        return result

    def _collect_schedule(self):
        result = {}
        if str(self.shift_supervisor or "").strip():
            result[SHIFT_SUPERVISOR_KEY] = {"supervisor": str(self.shift_supervisor).strip()}
        for slot_id, key in SUPERVISOR_SLOT_KEYS.items():
            name = str(self.supervisor_slots.get(slot_id, "") or "").strip()
            if name:
                result[key] = {"supervisor": name}
        override_lines = [
            line
            for line, var in self.line_override_vars.items()
            if var.get()
        ]
        if override_lines:
            result[LINE_OVERRIDE_META_KEY] = {"lines": override_lines}
        for (op, line), cell in self.cells.items():
            if cell.worker:
                entry = {"worker": cell.worker}
                if cell.extra_worker:
                    entry["extra_worker"] = cell.extra_worker
                if cell.supervisor:
                    entry["supervisor"] = cell.supervisor
                result[f"{op}|{line}"] = entry
        return result

    def _save(self):
        slot_time = self._slot_time_for_save()
        if slot_time is None:
            popup_ok(self, tr("error_title", self.lang), tr("invalid_schedule_time", self.lang),
                     kind="error", theme_mode=self.theme_mode)
            return
        if not self._validate_lev1_supervisors():
            popup_ok(self, tr("validation", self.lang), tr("lev1_needs_supervisor", self.lang),
                     kind="warning", theme_mode=self.theme_mode)
            return

        schedule = self._collect_schedule()
        # 라인이슈 메타 보존 (로드 실패해도 저장 계속)
        try:
            loaded_now, _ = load_schedule_with_api(self.shift_type, self.date, slot_time=slot_time)
            if isinstance(loaded_now, dict) and LINE_ISSUE_META_KEY in loaded_now:
                schedule[LINE_ISSUE_META_KEY] = loaded_now[LINE_ISSUE_META_KEY]
        except Exception:
            pass

        # 라인이슈 diff 계산 (저장 전)
        line_change_log = None
        if self._li_original_snapshot is not None:
            new_assignments = {
                k: v
                for k, v in schedule.items()
                if k not in (LINE_ISSUE_META_KEY, LINE_OVERRIDE_META_KEY)
            }
            changes = []
            all_keys = set(self._li_original_snapshot.keys()) | set(new_assignments.keys())
            for k in sorted(all_keys):
                old_val = self._li_original_snapshot.get(k)
                new_val = new_assignments.get(k)
                if old_val != new_val:
                    old_name = ""
                    new_name = ""
                    if isinstance(old_val, dict):
                        w = old_val.get("worker")
                        old_name = w.get("name", "") if isinstance(w, dict) else str(w) if w else ""
                    if isinstance(new_val, dict):
                        w = new_val.get("worker")
                        new_name = w.get("name", "") if isinstance(w, dict) else str(w) if w else ""
                    changes.append({"cell": k, "from": old_name, "to": new_name})
            if changes:
                line_change_log = changes

        # ── API 저장 (실패 시 팝업 후 중단) ──────────────────────
        try:
            save_schedule_with_api(
                self.shift_type, self.date, schedule,
                slot_time=slot_time, line_change_log=line_change_log,
            )
        except Exception as e:
            popup_ok(self, "Save Failed", f"Failed to save to server.\n\n{e}",
                     kind="error", theme_mode=self.theme_mode)
            return

        self._li_original_snapshot = None

        # 슬롯 변경 시 이전 슬롯 삭제 (실패해도 저장은 성공으로 처리)
        if (
            self._loaded_shift_type == self.shift_type
            and self._loaded_slot_time is not None
            and self._loaded_slot_time != slot_time
        ):
            try:
                delete_schedule_with_api(self.shift_type, self.date, slot_time=self._loaded_slot_time)
            except Exception:
                pass

        self._loaded_shift_type = self.shift_type
        self._loaded_slot_time = slot_time
        self._loaded_slot_exists = True
        self._slot_time_user_edited = True
        self.slot_var.set(slot_time)
        self._refresh_titles()
        # ── 저장 성공 팝업 ────────────────────────────────────────
        popup_ok(
            self, "Saved",
            f"{self.date.strftime('%Y-%m-%d')}  {shift_display(self.shift_type, self.lang)}  [{slot_time}]\nSaved to server successfully.",
            kind="info", theme_mode=self.theme_mode,
        )

    def _load_existing(self):
        schedule = self._loaded_schedule if isinstance(self._loaded_schedule, dict) else {}
        worker_map = {w["name"]: w for w in self.data["workers"]}
        self.shift_supervisor = ""
        header_entry = schedule.get(SHIFT_SUPERVISOR_KEY)
        if isinstance(header_entry, dict):
            self.shift_supervisor = str(header_entry.get("supervisor", "")).strip()
        elif isinstance(header_entry, str):
            self.shift_supervisor = header_entry.strip()
        for slot_id, key in SUPERVISOR_SLOT_KEYS.items():
            entry = schedule.get(key)
            if isinstance(entry, dict):
                self.supervisor_slots[slot_id] = str(entry.get("supervisor", "")).strip()
            elif isinstance(entry, str):
                self.supervisor_slots[slot_id] = entry.strip()
        # 코너 셀(SHIFT_SUPERVISOR_KEY) = Site Supervisor 로 그대로 사용.
        # 상단 슬롯은 quality / production_1 / production_2 — 별도 키로 로드됨.
        self._update_supervisor_header_button()
        self._update_supervisor_slot_buttons()

        override_entry = schedule.get(LINE_OVERRIDE_META_KEY)
        if isinstance(override_entry, dict):
            override_lines = override_entry.get("lines", [])
        else:
            override_lines = []
        if isinstance(override_lines, list):
            for line in override_lines:
                var = self.line_override_vars.get(line)
                if var:
                    var.set(True)

        for key, stored in schedule.items():
            if key in (SHIFT_SUPERVISOR_KEY, LINE_OVERRIDE_META_KEY, LINE_ISSUE_META_KEY):
                continue
            if self._is_supervisor_slot_key(key):
                continue
            if "|" not in key:
                continue
            op, line = key.split("|", 1)
            cell = self.cells.get((op, line))
            if cell:
                extra_worker_data = None
                if isinstance(stored, dict) and "worker" in stored:
                    worker_data = stored.get("worker")
                    extra_worker_data = stored.get("extra_worker")
                    supervisor_name = str(stored.get("supervisor", "")).strip()
                elif isinstance(stored, dict) and isinstance(stored.get("workers"), list):
                    stored_workers = stored.get("workers")
                    worker_data = stored_workers[0] if stored_workers else None
                    extra_worker_data = stored_workers[1] if len(stored_workers) > 1 else None
                    supervisor_name = str(stored.get("supervisor", "")).strip()
                else:
                    worker_data = stored
                    supervisor_name = ""
                if not isinstance(worker_data, dict):
                    continue
                name = worker_data.get("name", "")
                if not name:
                    continue
                worker = worker_map.get(name, worker_data)
                if not self._worker_allowed_for_cell(worker, op, line, target_cell=cell):
                    continue
                cell.set_worker(worker)
                if isinstance(extra_worker_data, dict):
                    extra_name = extra_worker_data.get("name", "")
                    extra_worker = worker_map.get(extra_name, extra_worker_data)
                    if (
                        extra_name
                        and cell._supports_extra_worker()
                        and self._worker_allowed_for_cell(extra_worker, op, line, target_cell=cell)
                    ):
                        cell.set_extra_worker(extra_worker)
                if supervisor_name:
                    cell.set_supervisor(supervisor_name)

    def _clear_all(self):
        if not popup_ask(self, tr("clear_all", self.lang), tr("clear_confirm", self.lang),
                         theme_mode=self.theme_mode):
            return
        for cell in self.cells.values():
            cell.set_worker(None)
        self.shift_supervisor = ""
        self.supervisor_slots = {slot_id: "" for slot_id, _ in SUPERVISOR_SLOTS}
        for var in self.line_override_vars.values():
            var.set(False)
        self._line_change_source_line = None
        self._update_supervisor_header_button()
        self._update_supervisor_slot_buttons()
        self._update_line_header_styles()
