import calendar
import datetime

import tkinter as tk
from tkinter import messagebox, simpledialog

from custom_chrome import apply_custom_chrome
from data_store import load_data_with_api, verify_qc_pin
from popup import popup_ok, popup_ask
from font_theme import apply_named_fonts, default_display_family, default_semibold_family, default_text_family
from i18n import shift_display, tr
from schedule_storage import get_schedule_index_with_api, load_schedule_with_api, get_line_issue_meta, delete_schedule_with_api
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

LEV_COLORS = {1: "#d4939c", 2: "#d0af83", 3: "#88b79e", 4: "#88b79e"}
LEV_BG = {1: "#382b31", 2: "#393327", 3: "#2a3933", 4: "#2a3933"}

FONT_HERO = ("Segoe UI", 18, "bold")
FONT_SECTION = ("Segoe UI", 13, "bold")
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

_apply_theme(DEFAULT_THEME_MODE)


def _apply_fonts(widget):
    global FONT_HERO, FONT_SECTION, FONT_UI, FONT_UI_SM, FONT_UI_SB, FONT_TABLE_HDR
    apply_named_fonts(widget)
    display_family = default_display_family(widget)
    text_family = default_text_family(widget)
    semibold_family = default_semibold_family(widget)
    FONT_HERO = (display_family, 18, "bold")
    FONT_SECTION = (semibold_family, 13, "bold")
    FONT_UI = (text_family, 10)
    FONT_UI_SM = (text_family, 9)
    FONT_UI_SB = (semibold_family, 10, "bold")
    FONT_TABLE_HDR = (semibold_family, 10, "bold")


def _apply_table_palette(mode):
    global TABLE_HDR_BG, TABLE_HDR_FG, TABLE_OP_BG, TABLE_OP_FG
    global TABLE_CORNER_BG, TABLE_SPECIAL_HDR_BG, TABLE_SPECIAL_HDR_FG, TABLE_SPECIAL_CELL_BG
    if mode == "light":
        TABLE_HDR_BG = "#d7dde6"
        TABLE_HDR_FG = "#273343"
        TABLE_OP_BG = "#e5eaf1"
        TABLE_OP_FG = "#425064"
        TABLE_CORNER_BG = "#cfd6e0"
        TABLE_SPECIAL_HDR_BG = "#d7ddd2"
        TABLE_SPECIAL_HDR_FG = "#38483a"
        TABLE_SPECIAL_CELL_BG = "#edf1f6"
    else:
        TABLE_HDR_BG = "#3a4455"
        TABLE_HDR_FG = "#eef2f7"
        TABLE_OP_BG = "#2f3846"
        TABLE_OP_FG = "#c7cfdb"
        TABLE_CORNER_BG = "#2b3341"
        TABLE_SPECIAL_HDR_BG = "#4a4f45"
        TABLE_SPECIAL_HDR_FG = "#e8ecdf"
        TABLE_SPECIAL_CELL_BG = "#2a313d"

SPECIAL_LINE_NAMES = {"rework", "damper"}
LINE_LEADER_SKILL = "Line Leader"
LINE_LEADER_ROW_KEY = "__LINE_LEADER__"
SHIFT_SUPERVISOR_KEY = "__SHIFT_SUPERVISOR__|__HEADER__"


def _is_special_line(line_name):
    return str(line_name).strip().lower() in SPECIAL_LINE_NAMES


def _is_primary_line_column(line_name):
    return str(line_name).strip().lower().startswith("line ")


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


def _parse_schedule_entry(value):
    if isinstance(value, dict) and "worker" in value:
        worker_data = value.get("worker")
        supervisor = str(value.get("supervisor", "")).strip()
    else:
        worker_data = value
        supervisor = ""
    if not isinstance(worker_data, dict):
        return None, ""
    return worker_data, supervisor


class PreviewWindow(tk.Toplevel):
    def __init__(self, parent, date_obj, shift_type, slot_time, lang, on_open):
        super().__init__(parent)
        _apply_fonts(self)
        self.date_obj = date_obj
        self.shift_type = shift_type
        self.slot_time = slot_time
        self.lang = lang
        self.on_open = on_open
        self.data, _load_src = load_data_with_api()
        self.theme_mode = _apply_theme(str(self.data.get("theme", DEFAULT_THEME_MODE)).strip().lower())
        _apply_table_palette(self.theme_mode)
        _sched, _src = load_schedule_with_api(shift_type, date_obj, slot_time=slot_time)
        self.schedule = _sched or {}

        title = f"{date_obj.strftime('%Y-%m-%d')} {shift_type}"
        if self.slot_time:
            title += f" {self.slot_time}"
        self.title(title)
        self.configure(bg=BG_APP)
        self.resizable(True, True)
        self.grab_set()

        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(1220, max(920, sw - 120))
        h = min(760, max(560, sh - 140))
        px = max(0, parent.winfo_rootx() + (parent.winfo_width() - w) // 2)
        py = max(0, parent.winfo_rooty() + (parent.winfo_height() - h) // 2)
        self.geometry(f"{w}x{h}+{px}+{py}")
        self._chrome = apply_custom_chrome(
            self,
            tr("preview_open", self.lang),
            bg_title=NAV_BG,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=False,
            enable_maximize=True,
            enable_resize=True,
            min_size=(820, 500),
        )
        self._build()

    def _build(self):
        color = ACCENT_MORNING if self.shift_type == "Morning" else ACCENT_NIGHT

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
        hdr.pack(fill="x", padx=6, pady=(6, 0))
        tk.Label(
            hdr,
            text=(
                f"{shift_display(self.shift_type, self.lang)} | "
                f"{self.date_obj.strftime('%Y / %m / %d')}"
                + (f" | {self.slot_time}" if self.slot_time else "")
            ),
            font=FONT_HERO,
            bg=BG_SHELL,
            fg=color,
        ).pack(side="left")

        RoundedButton(
            hdr,
            text=tr("open_for_edit", self.lang),
            command=self._open_edit,
            bg=color,
            fg=BG_APP,
            font=FONT_UI_SB,
            radius=11,
            padx=14,
            pady=6,
        ).pack(side="right")

        tk.Frame(shell, bg=BORDER, height=1).pack(fill="x", pady=10)
        legend = tk.Frame(shell, bg=BG_SHELL)
        legend.pack(fill="x", pady=(0, 8))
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
                font=FONT_UI_SM,
                bg=LEV_BG[lv],
                fg=LEV_COLORS[lv],
                padx=6,
                pady=2,
            ).pack(side="left", padx=3)

        canvas_frame = tk.Frame(shell, bg=BG_SHELL)
        canvas_frame.pack(fill="both", expand=True, pady=(0, 4))
        canvas = tk.Canvas(canvas_frame, bg=BG_SHELL, highlightthickness=0)
        x_sc = tk.Scrollbar(canvas_frame, orient="horizontal", command=canvas.xview)
        y_sc = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        canvas.config(xscrollcommand=x_sc.set, yscrollcommand=y_sc.set)
        x_sc.pack(side="bottom", fill="x")
        y_sc.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        table = tk.Frame(canvas, bg=BG_SHELL)
        self._preview_canvas = canvas
        self._preview_table = table
        self._preview_window = canvas.create_window((0, 0), window=table, anchor="nw")
        table.bind("<Configure>", lambda _e: self._sync_preview_viewport())
        canvas.bind("<Configure>", self._on_preview_canvas_configure)
        self._build_preview_table(table)
        self._sync_preview_viewport()

    def _on_preview_canvas_configure(self, _event):
        self._sync_preview_viewport()

    def _sync_preview_viewport(self):
        if not hasattr(self, "_preview_canvas") or not hasattr(self, "_preview_window"):
            return
        self._preview_canvas.update_idletasks()
        req_w = self._preview_table.winfo_reqwidth()
        req_h = self._preview_table.winfo_reqheight()
        can_w = self._preview_canvas.winfo_width()
        target_w = max(req_w, can_w)
        self._preview_canvas.itemconfigure(self._preview_window, width=target_w)
        self._preview_canvas.configure(scrollregion=(0, 0, target_w, req_h))

    def _build_preview_table(self, table):
        lines = self.data.get("lines", [])
        ops = self.data.get("ops", [])
        op_start_row = 1
        line_leader_row = len(ops) + 1
        shift_supervisor = ""
        header_entry = self.schedule.get(SHIFT_SUPERVISOR_KEY)
        if isinstance(header_entry, dict):
            shift_supervisor = str(header_entry.get("supervisor", "")).strip()
        elif isinstance(header_entry, str):
            shift_supervisor = header_entry.strip()
        leader_lines = [line for line in lines if _is_primary_line_column(line) and not _is_special_line(line)]
        leader_line_set = set(leader_lines)
        special_indices = [idx for idx, line in enumerate(lines) if _is_special_line(line)]
        first_special_idx = min(special_indices) if special_indices else None
        worker_map = {w["name"]: w for w in self.data.get("workers", [])}

        for col in range(len(lines) + 1):
            minsize = 104 if col == 0 else 94
            table.grid_columnconfigure(col, weight=1, minsize=minsize)
        table.grid_rowconfigure(0, weight=0, minsize=36)
        for row in range(op_start_row, line_leader_row):
            table.grid_rowconfigure(row, weight=1, minsize=38)
        table.grid_rowconfigure(line_leader_row, weight=0, minsize=38)

        corner_text = tr("supervisor", self.lang)
        if shift_supervisor:
            corner_text += f"\n{shift_supervisor}"
        else:
            corner_text += "\n-"

        tk.Label(
            table,
            text=corner_text,
            font=(FONT_UI_SB[0], 8, "bold"),
            bg=TABLE_CORNER_BG,
            fg=TEXT_PRIMARY if shift_supervisor else TEXT_MUTED,
            width=12,
            highlightthickness=1,
            highlightbackground=BORDER,
            justify="center",
            padx=8,
            pady=3,
        ).grid(row=0, column=0, sticky="nsew", padx=1, pady=1, ipady=3)

        for c, line in enumerate(lines):
            is_special = _is_special_line(line)
            left_pad = TABLE_SPECIAL_DIVIDER_PADX if first_special_idx is not None and c == first_special_idx else 1
            tk.Label(
                table,
                text=line,
                font=FONT_TABLE_HDR,
                bg=TABLE_SPECIAL_HDR_BG if is_special else TABLE_HDR_BG,
                fg=TABLE_SPECIAL_HDR_FG if is_special else TABLE_HDR_FG,
                width=10,
                highlightthickness=1,
                highlightbackground=BORDER,
                padx=6,
                pady=3,
            ).grid(row=0, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1, ipady=3)

        tk.Label(
            table,
            text=tr("line_leader", self.lang),
            font=FONT_TABLE_HDR,
            bg=TABLE_HDR_BG,
            fg=TABLE_HDR_FG,
            width=12,
            anchor="w",
            padx=8,
            highlightthickness=1,
            highlightbackground=BORDER,
        ).grid(row=line_leader_row, column=0, sticky="nsew", padx=1, pady=1, ipady=4)

        for c, line in enumerate(lines):
            key = f"{LINE_LEADER_ROW_KEY}|{line}"
            worker_data, supervisor_name = _parse_schedule_entry(self.schedule.get(key))
            is_special = _is_special_line(line)
            left_pad = TABLE_SPECIAL_DIVIDER_PADX if first_special_idx is not None and c == first_special_idx else 1
            if line in leader_line_set and worker_data:
                name = worker_data.get("name", "")
                worker = worker_map.get(name, worker_data)
                lev = _worker_skill_level(worker, LINE_LEADER_SKILL)
                if lev is None:
                    lev = int(worker.get("lev", 1))
                bg_c = LEV_BG.get(lev, BG_PANEL_ALT)
                fg_c = LEV_COLORS.get(lev, TEXT_PRIMARY)
                text = name if not supervisor_name else f"{name}\nS: {supervisor_name}"
                tk.Label(
                    table,
                    text=text,
                    font=FONT_UI_SB,
                    bg=bg_c,
                    fg=fg_c,
                    width=10,
                    padx=4,
                    pady=3,
                ).grid(row=line_leader_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1, ipady=4)
            else:
                tk.Frame(
                    table,
                    bg=TABLE_SPECIAL_CELL_BG if is_special else BG_PANEL_ALT,
                    width=94,
                    height=36,
                ).grid(row=line_leader_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1)

        for r, op in enumerate(ops):
            tk.Label(
                table,
                text=op,
                font=FONT_TABLE_HDR,
                bg=TABLE_OP_BG,
                fg=TABLE_OP_FG,
                width=12,
                anchor="w",
                padx=8,
                highlightthickness=1,
                highlightbackground=BORDER,
            ).grid(row=r + op_start_row, column=0, sticky="nsew", padx=1, pady=1, ipady=4)

            for c, line in enumerate(lines):
                key = f"{op}|{line}"
                worker_data, supervisor_name = _parse_schedule_entry(self.schedule.get(key))
                is_special = _is_special_line(line)
                left_pad = TABLE_SPECIAL_DIVIDER_PADX if first_special_idx is not None and c == first_special_idx else 1
                if worker_data:
                    name = worker_data.get("name", "")
                    worker = worker_map.get(name, worker_data)
                    skill_name = line if _is_special_line(line) else op
                    lev = _worker_skill_level(worker, skill_name)
                    if lev is None:
                        lev = int(worker.get("lev", 1))
                    bg_c = LEV_BG.get(lev, BG_PANEL_ALT)
                    fg_c = LEV_COLORS.get(lev, TEXT_PRIMARY)
                    text = name if not supervisor_name else f"{name}\nS: {supervisor_name}"
                    tk.Label(
                        table,
                        text=text,
                        font=FONT_UI_SB,
                        bg=bg_c,
                        fg=fg_c,
                        width=10,
                        padx=4,
                        pady=3,
                    ).grid(row=r + op_start_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1, ipady=4)
                else:
                    tk.Frame(
                        table,
                        bg=TABLE_SPECIAL_CELL_BG if is_special else BG_PANEL_ALT,
                        width=94,
                        height=36,
                    ).grid(
                        row=r + op_start_row, column=c + 1, sticky="nsew", padx=(left_pad, 1), pady=1
                    )

    def _open_edit(self):
        self.destroy()
        self.on_open(self.shift_type, self.date_obj, self.slot_time)


class HistoryWindow(tk.Toplevel):
    def __init__(self, parent, lang, on_open_schedule):
        super().__init__(parent)
        _apply_fonts(self)
        self.lang = lang
        self.on_open_schedule = on_open_schedule
        self.data, _load_src = load_data_with_api()
        self.theme_mode = _apply_theme(str(self.data.get("theme", DEFAULT_THEME_MODE)).strip().lower())
        _apply_table_palette(self.theme_mode)
        self.saved = get_schedule_index_with_api()
        today = datetime.date.today()
        self.year = today.year
        self.month = today.month

        self.title(tr("schedule_history", self.lang))
        self.configure(bg=BG_APP)
        self.resizable(True, True)
        self.grab_set()

        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(1180, max(920, sw - 120))
        h = min(760, max(620, sh - 140))
        px = max(0, parent.winfo_rootx() + (parent.winfo_width() - w) // 2)
        py = max(0, parent.winfo_rooty() + (parent.winfo_height() - h) // 2)
        self.geometry(f"{w}x{h}+{px}+{py}")
        self._chrome = apply_custom_chrome(
            self,
            tr("schedule_history", self.lang),
            bg_title=NAV_BG,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=False,
            enable_maximize=True,
            enable_resize=True,
            min_size=(860, 560),
        )
        self._build()

    def _build(self):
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
        hdr.pack(fill="x", padx=6, pady=(6, 0))
        tk.Label(hdr, text=tr("schedule_history", self.lang), font=FONT_HERO, bg=BG_SHELL, fg=TEXT_PRIMARY).pack(side="left")
        RoundedButton(
            hdr,
            text=tr("close", self.lang),
            command=self.destroy,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            font=FONT_UI_SB,
            radius=11,
            padx=14,
            pady=6,
        ).pack(side="right")

        tk.Frame(shell, bg=BORDER, height=1).pack(fill="x", pady=10)

        body = tk.Frame(shell, bg=BG_SHELL)
        body.pack(fill="both", expand=True)
        body.bind("<Configure>", self._sync_history_layout)
        self._history_body = body

        self.cal_frame = tk.Frame(body, bg=BG_SHELL)
        self.cal_frame.pack(side="left", fill="both", expand=True)

        self.side_shell = RoundedPanel(
            body,
            bg_color=BG_PANEL,
            border_color=BORDER,
            border_width=1,
            radius=18,
            padding=12,
            width=250,
            canvas_bg=BG_SHELL,
        )
        self.side_shell.pack(side="right", fill="y", padx=(12, 0))
        self.side_shell.pack_propagate(False)
        self.side_frame = self.side_shell.content

        self._build_side_empty()
        self._build_calendar()
        self.after(30, self._sync_history_layout)

    def _sync_history_layout(self, _event=None):
        if not hasattr(self, "side_shell") or not hasattr(self, "_history_body"):
            return
        width = max(1, self._history_body.winfo_width())
        target = max(240, min(360, int(width * 0.34)))
        self.side_shell.configure(width=target)

    def _build_calendar(self):
        for widget in self.cal_frame.winfo_children():
            widget.destroy()

        nav = tk.Frame(self.cal_frame, bg=BG_SHELL)
        nav.pack(fill="x", pady=(0, 10))

        RoundedButton(
            nav,
            text="<",
            command=self._prev_month,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            font=FONT_UI_SB,
            radius=10,
            padx=14,
            pady=5,
            width=38,
            height=30,
        ).pack(side="left")

        tk.Label(
            nav,
            text=f"{self.year}년 {self.month:02d}월" if self.lang == "ko" else f"{self.year}-{self.month:02d}",
            font=FONT_SECTION,
            bg=BG_SHELL,
            fg=TEXT_PRIMARY,
        ).pack(side="left", expand=True)

        RoundedButton(
            nav,
            text=">",
            command=self._next_month,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            font=FONT_UI_SB,
            radius=10,
            padx=14,
            pady=5,
            width=38,
            height=30,
        ).pack(side="right")

        grid = tk.Frame(self.cal_frame, bg=BG_SHELL)
        grid.pack(fill="both", expand=True)
        for i in range(7):
            grid.grid_columnconfigure(i, weight=1, minsize=94, uniform="history_day_col")

        if self.lang == "ko":
            weekdays = ["월", "화", "수", "목", "금", "토", "일"]
        elif self.lang == "es":
            weekdays = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
        else:
            weekdays = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        for i, day_name in enumerate(weekdays):
            day_fg = ACCENT_NIGHT if i == 5 else (ACCENT_DANGER if i == 6 else TEXT_MUTED)
            tk.Label(grid, text=day_name, font=FONT_UI_SM, bg=BG_SHELL, fg=day_fg).grid(
                row=0, column=i, sticky="ew", padx=3, pady=(0, 5)
            )
        cal = calendar.Calendar(firstweekday=0).monthdayscalendar(self.year, self.month)
        today = datetime.date.today()

        for r, week in enumerate(cal):
            for c, day in enumerate(week):
                if day == 0:
                    empty = tk.Frame(grid, bg=BG_SHELL, width=88, height=72)
                    empty.grid(row=r + 1, column=c, padx=3, pady=3, sticky="nsew")
                    empty.grid_propagate(False)
                    continue

                day_date = datetime.date(self.year, self.month, day)
                entries = self.saved.get(day_date, [])
                shift_names = {entry["shift"] for entry in entries}
                morning_count = sum(1 for entry in entries if entry["shift"] == "Morning")
                night_count = sum(1 for entry in entries if entry["shift"] == "Night")
                has_m = "Morning" in shift_names
                has_n = "Night" in shift_names
                is_today = day_date == today
                has_any = bool(entries)

                if is_today:
                    cell_bg = "#2b3341"
                    border = ACCENT_NIGHT
                elif has_any:
                    cell_bg = "#2b3833"
                    border = ACCENT_OK
                else:
                    cell_bg = BG_PANEL_ALT
                    border = BORDER

                cell = RoundedPanel(
                    grid,
                    bg_color=cell_bg,
                    border_color=border,
                    border_width=1,
                    radius=12,
                    padding=4,
                    width=88,
                    height=72,
                    canvas_bg=BG_SHELL,
                )
                cell.grid(row=r + 1, column=c, padx=3, pady=3, sticky="nsew")
                slot = cell.content

                day_fg = ACCENT_NIGHT if c == 5 else (ACCENT_DANGER if c == 6 else TEXT_PRIMARY)
                tk.Label(slot, text=str(day), font=FONT_UI_SB, bg=cell_bg, fg=day_fg).pack(anchor="nw")

                badge = tk.Frame(slot, bg=cell_bg)
                badge.pack(side="bottom", anchor="w")
                if has_m:
                    morning_text = "M" if morning_count <= 1 else f"M{morning_count}"
                    tk.Label(
                        badge,
                        text=morning_text,
                        font=FONT_UI_SM,
                        bg=cell_bg,
                        fg=ACCENT_MORNING,
                    ).pack(side="left", padx=(0, 4))
                if has_n:
                    night_text = "N" if night_count <= 1 else f"N{night_count}"
                    tk.Label(
                        badge,
                        text=night_text,
                        font=FONT_UI_SM,
                        bg=cell_bg,
                        fg=ACCENT_NIGHT,
                    ).pack(side="left")

                if has_any:
                    self._bind_click_recursive(cell, lambda _e, d=day_date: self._on_date_click(d))

    def _build_side_empty(self):
        for widget in self.side_frame.winfo_children():
            widget.destroy()
        tk.Label(
            self.side_frame,
            text=tr("history_empty_hint", self.lang),
            font=FONT_UI,
            bg=BG_PANEL,
            fg=TEXT_MUTED,
            wraplength=190,
            justify="center",
        ).place(relx=0.5, rely=0.5, anchor="center")

    def _build_side_date(self, date_obj):
        for widget in self.side_frame.winfo_children():
            widget.destroy()

        tk.Label(
            self.side_frame,
            text=date_obj.strftime("%Y / %m / %d"),
            font=FONT_SECTION,
            bg=BG_PANEL,
            fg=TEXT_PRIMARY,
        ).pack(pady=(8, 8))
        tk.Frame(self.side_frame, bg=BORDER, height=1).pack(fill="x", pady=(0, 10))

        entries = self.saved.get(date_obj, [])
        if not entries:
            self._build_side_empty()
            return

        grouped = {"Morning": [], "Night": []}
        for entry in entries:
            grouped.setdefault(entry["shift"], []).append(entry)

        for shift in ("Morning", "Night"):
            shift_entries = grouped.get(shift, [])
            if not shift_entries:
                continue

            shift_entries = sorted(
                shift_entries,
                key=lambda item: (item["slot_time"] or "99:99", item.get("id", 0)),
            )
            color = ACCENT_MORNING if shift == "Morning" else ACCENT_NIGHT
            card_height = 58 + (len(shift_entries) * 48)
            card = RoundedPanel(
                self.side_frame,
                bg_color=BG_PANEL_ALT,
                border_color=color,
                border_width=1,
                radius=12,
                padding=10,
                height=card_height,
                canvas_bg=BG_PANEL,
            )
            card.pack(fill="x", pady=6)
            body = card.content

            tk.Label(
                body,
                text=shift_display(shift, self.lang),
                font=FONT_UI_SB,
                bg=BG_PANEL_ALT,
                fg=color,
                anchor="w",
            ).pack(fill="x")

            for entry in shift_entries:
                row = tk.Frame(body, bg=BG_PANEL_ALT)
                row.pack(fill="x", pady=(8, 0))

                slot_text = entry["slot_time"] or "-"
                slot_wrap = tk.Frame(row, bg=BG_PANEL_ALT)
                slot_wrap.pack(side="left")
                tk.Label(
                    slot_wrap,
                    text=slot_text,
                    font=FONT_UI_SM,
                    bg=BG_PANEL_ALT,
                    fg=TEXT_PRIMARY,
                    width=7,
                    anchor="w",
                ).pack(side="left")
                action_wrap = tk.Frame(row, bg=BG_PANEL_ALT)
                action_wrap.pack(side="right", fill="x", expand=True)

                # Delete를 먼저 오른쪽에 고정 배치
                RoundedButton(
                    action_wrap,
                    text=tr("delete", self.lang),
                    command=lambda e=entry, d=date_obj: self._delete_history_entry(d, e),
                    bg=ACCENT_DANGER,
                    fg=BG_APP,
                    font=FONT_UI_SB,
                    radius=10,
                    padx=10,
                    pady=6,
                    height=32,
                ).pack(side="right")

                # LC tag: schedules created through Line Change show a compact badge.
                _is_line_issue = bool(entry.get("is_line_issue"))
                if _is_line_issue:
                    RoundedButton(
                        action_wrap,
                        text=tr("line_issue_tag", self.lang),
                        command=lambda: None,
                        bg="#ff7f6f",
                        fg=BG_APP,
                        font=FONT_UI_SB,
                        radius=10,
                        padx=10,
                        pady=6,
                        height=32,
                    ).pack(side="left")

                RoundedButton(
                    action_wrap,
                    text=tr("preview_open", self.lang),
                    command=lambda e=entry, d=date_obj: self._open_preview(d, e["shift"], e["slot_time"]),
                    bg=color,
                    fg=BG_APP,
                    font=FONT_UI_SB,
                    radius=10,
                    padx=12,
                    pady=6,
                    height=32,
                ).pack(side="left", padx=(6, 0), fill="x", expand=True)

    def _bind_click_recursive(self, widget, handler):
        widget.bind("<Button-1>", handler)
        for child in widget.winfo_children():
            self._bind_click_recursive(child, handler)

    def _on_date_click(self, date_obj):
        self._build_side_date(date_obj)

    def _open_preview(self, date_obj, shift_type, slot_time):
        PreviewWindow(self, date_obj, shift_type, slot_time, self.lang, self.on_open_schedule)

    def _delete_history_entry(self, date_obj, entry):
        shift = str(entry.get("shift", "")).strip()
        slot_time = entry.get("slot_time")
        slot_text = slot_time or "-"
        if not shift:
            return

        if not popup_ask(
            self,
            tr("delete", self.lang),
            tr(
                "history_delete_confirm",
                self.lang,
                date=date_obj.strftime("%Y-%m-%d"),
                shift=shift_display(shift, self.lang),
                slot=slot_text,
            ),
            theme_mode=self.theme_mode,
        ):
            return
        pin = simpledialog.askstring(
            tr("qc_auth", self.lang),
            tr("enter_qc_pin", self.lang),
            parent=self,
            show="*",
        )
        _pin_data, _ = load_data_with_api()
        if not verify_qc_pin(_pin_data, pin):
            popup_ok(self, tr("qc_auth", self.lang), tr("qc_pin_required_delete", self.lang),
                     kind="warning", theme_mode=self.theme_mode)
            return

        try:
            delete_schedule_with_api(shift, date_obj, slot_time=slot_time)
        except Exception:
            popup_ok(self, tr("error_title", self.lang), tr("history_delete_failed", self.lang),
                     kind="error", theme_mode=self.theme_mode)
            return

        self.saved = get_schedule_index_with_api()
        self._build_calendar()
        self._build_side_date(date_obj)

    def _prev_month(self):
        if self.month == 1:
            self.year -= 1
            self.month = 12
        else:
            self.month -= 1
        self._build_calendar()

    def _next_month(self):
        if self.month == 12:
            self.year += 1
            self.month = 1
        else:
            self.month += 1
        self._build_calendar()
