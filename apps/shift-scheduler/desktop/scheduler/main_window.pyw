import datetime
import os
import subprocess
import sys
import time
from pathlib import Path


def _enable_windows_dpi_awareness():
    if sys.platform != "win32":
        return
    try:
        import ctypes

        try:
            ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
            return
        except Exception:
            pass
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
            return
        except Exception:
            pass
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    except Exception:
        pass


if sys.platform == "win32":
    _enable_windows_dpi_awareness()
    try:
        import ctypes

        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "portfolio.shiftops.scheduler"
        )
    except Exception:
        pass

try:
    import tkinter as tk
    from tkinter import messagebox
except ModuleNotFoundError:
    print("[TK ERROR] tkinter module is not available in this Python.")
    print("Install/repair Python with Tcl/Tk support, then run again.")
    raise SystemExit(1)

from admin_window import AdminWindow
from custom_chrome import apply_custom_chrome
from data_store import verify_admin_pin, load_data_with_api, save_data_with_api, DEFAULT_DATA
from popup import popup_ok, popup_ask
from font_theme import apply_named_fonts, default_display_family, default_semibold_family, default_text_family
from history_window import HistoryWindow
from i18n import shift_display, tr
from schedule_storage import (
    current_slot_time,
    list_schedule_entries_with_api,
    make_line_issue_schedule_copy_with_api,
    schedule_exists_with_api,
)
from schedule_window import ScheduleWindow
from ui_kit import RoundedButton, RoundedPanel, mix_color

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
        "ACCENT_LINE_CHANGE": "#ff7f6f",
        "NAV_BG": "#151a21",
        "NAV_PILL": "#252c36",
        "NAV_TEXT": "#d9e0ea",
        "HERO_BG": "#12161d",
        "HERO_OVERLAY": "#1a2029",
        "HERO_STRIPE_BASE": "#3a4250",
        "HERO_HEAD": "#f2f4f7",
        "HERO_SUB": "#adb5c2",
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
        "ACCENT_LINE_CHANGE": "#d96b5c",
        "NAV_BG": "#f8fafc",
        "NAV_PILL": "#e6ebf2",
        "NAV_TEXT": "#2c3746",
        "HERO_BG": "#f2f5f8",
        "HERO_OVERLAY": "#ffffff",
        "HERO_STRIPE_BASE": "#bcc5d1",
        "HERO_HEAD": "#1b222c",
        "HERO_SUB": "#5f6a79",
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
ACCENT_LINE_CHANGE = "#ff7f6f"
NAV_BG = "#151a21"
NAV_PILL = "#252c36"
NAV_TEXT = "#d9e0ea"
HERO_BG = "#12161d"
HERO_OVERLAY = "#1a2029"
HERO_STRIPE_BASE = "#3a4250"
HERO_HEAD = "#f2f4f7"
HERO_SUB = "#adb5c2"

FONT_HERO = ("Segoe UI", 34, "bold")
FONT_SECTION = ("Segoe UI", 18, "bold")
FONT_TITLE = ("Segoe UI", 15, "bold")
FONT_UI = ("Segoe UI", 10)
FONT_UI_LG = ("Segoe UI", 11)
FONT_UI_SB = ("Segoe UI", 11, "bold")
FONT_KEYPAD = ("Segoe UI", 13, "bold")
MAIN_HERO_TITLE = "ShiftOps Command Center"
MAIN_SECTION_PADX = 36
CONTROL_ROW_HEIGHT = 40
CONTROL_BUTTON_HEIGHT = 30

_apply_theme(DEFAULT_THEME_MODE)


def _scaled_font_size(size, scale=1.0):
    return max(8, int(round(size * max(1.0, scale))))


def _apply_fonts(widget, scale=1.0):
    global FONT_HERO, FONT_SECTION, FONT_TITLE, FONT_UI, FONT_UI_LG, FONT_UI_SB, FONT_KEYPAD
    apply_named_fonts(widget)
    display_family = default_display_family(widget)
    text_family = default_text_family(widget)
    semibold_family = default_semibold_family(widget)
    FONT_HERO = (display_family, _scaled_font_size(34, scale), "bold")
    FONT_SECTION = (semibold_family, _scaled_font_size(18, scale), "bold")
    FONT_TITLE = (semibold_family, _scaled_font_size(15, scale), "bold")
    FONT_UI = (text_family, _scaled_font_size(10, scale))
    FONT_UI_LG = (text_family, _scaled_font_size(11, scale))
    FONT_UI_SB = (semibold_family, _scaled_font_size(11, scale), "bold")
    FONT_KEYPAD = (semibold_family, _scaled_font_size(13, scale), "bold")

PIN_FAIL_LIMIT = 5
PIN_LOCK_BASE_SECONDS = 20
PIN_LOCK_MAX_SECONDS = 600
_PIN_GUARD = {"fails": 0, "lock_until": 0.0}


def _pin_seconds_left():
    return max(0, int(_PIN_GUARD["lock_until"] - time.time()))


def _pin_register_failure():
    _PIN_GUARD["fails"] += 1
    fails = _PIN_GUARD["fails"]
    if fails < PIN_FAIL_LIMIT:
        return 0

    # Exponential lockout to slow brute-force attacks.
    step = fails - PIN_FAIL_LIMIT
    lock_sec = min(PIN_LOCK_MAX_SECONDS, PIN_LOCK_BASE_SECONDS * (2**step))
    _PIN_GUARD["lock_until"] = time.time() + lock_sec
    return lock_sec


def _pin_register_success():
    _PIN_GUARD["fails"] = 0
    _PIN_GUARD["lock_until"] = 0.0


def _to_short_path(path):
    try:
        import ctypes

        buf = ctypes.create_unicode_buffer(4096)
        n = ctypes.windll.kernel32.GetShortPathNameW(path, buf, 4096)
        if n:
            return buf.value
    except Exception:
        pass
    return path


def _configure_tk_runtime():
    if os.environ.get("TCL_LIBRARY") and os.environ.get("TK_LIBRARY"):
        return

    script_dir = os.path.dirname(os.path.abspath(__file__))
    base_candidates = [
        getattr(sys, "base_prefix", sys.prefix),
        sys.prefix,
        os.path.dirname(sys.executable),
        script_dir,
        os.path.join(script_dir, "tcl_runtime"),
    ]

    seen = set()
    for base in base_candidates:
        if not base:
            continue
        tcl_candidates = [
            os.path.join(base, "tcl", "tcl8.6"),
            os.path.join(base, "lib", "tcl8.6"),
            os.path.join(base, "tcl8.6"),
        ]
        tk_candidates = [
            os.path.join(base, "tcl", "tk8.6"),
            os.path.join(base, "lib", "tk8.6"),
            os.path.join(base, "tk8.6"),
        ]
        for tcl_dir in tcl_candidates:
            for tk_dir in tk_candidates:
                key = (tcl_dir, tk_dir)
                if key in seen:
                    continue
                seen.add(key)
                if os.path.isfile(os.path.join(tcl_dir, "init.tcl")) and os.path.isfile(
                    os.path.join(tk_dir, "tk.tcl")
                ):
                    os.environ.setdefault("TCL_LIBRARY", _to_short_path(tcl_dir))
                    os.environ.setdefault("TK_LIBRARY", _to_short_path(tk_dir))
                    return


def _launch_startup_welcome():
    """Open the scheduler-only web entry screen before main window."""
    project_root = Path(__file__).resolve().parents[1]
    welcome_index = project_root / "frontend_preview" / "dist" / "index.html"

    if not welcome_index.exists():
        return True, None

    try:
        from welcome_webview_scheduler import show_welcome_webview
    except Exception:
        return True, None

    try:
        accepted, selected_theme_mode = show_welcome_webview(
            welcome_index,
            window_title="Production Line - Shift Scheduler",
            query_params={"context": "scheduler"},
        )
        if not accepted:
            return False, None
        if selected_theme_mode in {"dark", "light"}:
            return True, selected_theme_mode
        return True, None
    except Exception:
        return True, None



class DatePickerDialog(tk.Toplevel):
    def __init__(self, parent, shift_type, lang, callback):
        super().__init__(parent)
        self.callback = callback
        self.shift_type = shift_type
        self.lang = lang
        self._ui_scale = max(1.0, getattr(parent, "_ui_scale", getattr(parent, "_dpi_scale", 1.0)))

        color = ACCENT_MORNING if shift_type == "Morning" else ACCENT_NIGHT
        self.title(tr("date_select", self.lang))
        self.configure(bg=BG_APP)
        self.resizable(False, False)
        self.grab_set()

        def s(value):
            return max(1, int(round(value * self._ui_scale)))

        sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        max_w = max(430, sw - 32)
        max_h = max(330, sh - 32)
        w = min(max_w, max(430, s(430)))
        h = min(max_h, max(330, s(330)))
        px = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        px = max(0, min(sw - w, px))
        py = max(0, min(sh - h, py))
        self.geometry(f"{w}x{h}+{px}+{py}")

        self._chrome = apply_custom_chrome(
            self,
            tr("date_select", self.lang),
            bg_title=BG_SHELL,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=False,
            enable_resize=False,
            min_size=(w, h),
        )

        shell_card = RoundedPanel(
            self._chrome.content,
            bg_color=BG_SHELL,
            border_color=BORDER,
            border_width=1,
            radius=s(22),
            padding=s(16),
        )
        outer_pad = s(14)
        shell_card.pack(fill="both", expand=True, padx=outer_pad, pady=outer_pad)
        shell = shell_card.content
        self._date_shell = shell
        self._date_shell_card = shell_card
        self._date_outer_pad = outer_pad

        title_text = f"{shift_display(shift_type, self.lang)}  |  {tr('date_select', self.lang)}"
        tk.Label(
            shell,
            text=title_text,
            font=FONT_TITLE,
            bg=BG_SHELL,
            fg=color,
        ).pack(pady=(s(8), s(4)))
        tk.Label(
            shell,
            text=tr("choose_date", self.lang),
            font=FONT_UI,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack(pady=(0, s(14)))

        today = datetime.date.today()
        self.year = tk.IntVar(value=today.year)
        self.month = tk.IntVar(value=today.month)
        self.day = tk.IntVar(value=today.day)

        row = tk.Frame(shell, bg=BG_SHELL)
        row.pack()
        for label, var, lo, hi, width in [
            (tr("year", self.lang), self.year, 2020, 2099, 6),
            (tr("month", self.lang), self.month, 1, 12, 4),
            (tr("day", self.lang), self.day, 1, 31, 4),
        ]:
            col = tk.Frame(row, bg=BG_SHELL)
            col.pack(side="left", padx=s(10))
            tk.Label(col, text=label, font=FONT_UI, bg=BG_SHELL, fg=TEXT_MUTED).pack()
            tk.Spinbox(
                col,
                from_=lo,
                to=hi,
                textvariable=var,
                width=width,
                font=FONT_UI_SB,
                bg=BG_PANEL_ALT,
                fg=TEXT_PRIMARY,
                buttonbackground=BG_PANEL_ALT,
                highlightthickness=1,
                highlightcolor=color,
                relief="flat",
                justify="center",
            ).pack()

        RoundedButton(
            shell,
            text=f"{tr('open_schedule', self.lang)}  ->",
            command=self._confirm,
            bg=color,
            fg=BG_APP,
            font=FONT_UI_SB,
            radius=s(14),
            padx=s(24),
            pady=s(10),
        ).pack(pady=(s(22), s(6)))

        self._fit_dialog_to_content(parent, w, h)
        self.after(90, lambda: self._fit_dialog_to_content(parent, w, h))

    def _fit_dialog_to_content(self, parent, min_w, min_h):
        self.update_idletasks()
        need_w = max(min_w, self.winfo_reqwidth() + 8)
        need_h = max(min_h, self.winfo_reqheight() + 8)
        shell = getattr(self, "_date_shell", None)
        shell_card = getattr(self, "_date_shell_card", None)
        outer_pad = getattr(self, "_date_outer_pad", 14)
        if shell is not None and shell_card is not None:
            chrome_h = 42
            panel_pad = (shell_card.padding + shell_card.border_width) * 2
            need_w = max(need_w, shell.winfo_reqwidth() + panel_pad + (outer_pad * 2) + 8)
            need_h = max(need_h, shell.winfo_reqheight() + panel_pad + (outer_pad * 2) + chrome_h)

        sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        need_w = min(need_w, max(430, sw - 32))
        need_h = min(need_h, max(330, sh - 32))
        cur_w = self.winfo_width()
        cur_h = self.winfo_height()
        if need_w > cur_w or need_h > cur_h:
            px = parent.winfo_rootx() + (parent.winfo_width() - need_w) // 2
            py = parent.winfo_rooty() + (parent.winfo_height() - need_h) // 2
            px = max(0, min(sw - need_w, px))
            py = max(0, min(sh - need_h, py))
            self.geometry(f"{need_w}x{need_h}+{px}+{py}")

    def _confirm(self):
        try:
            selected_date = datetime.date(self.year.get(), self.month.get(), self.day.get())
            self.destroy()
            self.callback(self.shift_type, selected_date)
        except ValueError:
            popup_ok(self, tr("error_title", self.lang), tr("invalid_date", self.lang),
                     kind="error", theme_mode=getattr(self, "theme_mode", "dark"))


class LineIssueDialog(tk.Toplevel):
    def __init__(self, parent, lang):
        super().__init__(parent)
        self.parent_win = parent
        self.lang = lang
        self.today = datetime.date.today()
        self._entries = []
        self._ui_scale = max(1.0, getattr(parent, "_ui_scale", getattr(parent, "_dpi_scale", 1.0)))

        self.title(tr("line_issue", self.lang))
        self.configure(bg=BG_APP)
        self.resizable(False, False)
        self.grab_set()

        def s(value):
            return max(1, int(round(value * self._ui_scale)))

        sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        w = min(max(540, s(540)), max(540, sw - 32))
        h = min(max(560, s(560)), max(560, sh - 32))
        px = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        px = max(0, min(sw - w, px))
        py = max(0, min(sh - h, py))
        self.geometry(f"{w}x{h}+{px}+{py}")

        self._chrome = apply_custom_chrome(
            self,
            tr("line_issue", self.lang),
            bg_title=BG_SHELL,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=False,
            enable_resize=False,
            min_size=(w, h),
        )

        shell_card = RoundedPanel(
            self._chrome.content,
            bg_color=BG_SHELL,
            border_color=BORDER,
            border_width=1,
            radius=s(22),
            padding=s(16),
        )
        shell_card.pack(fill="both", expand=True, padx=s(14), pady=s(14))
        shell = shell_card.content

        tk.Label(
            shell,
            text=f"{tr('line_issue', self.lang)}  |  {self.today.strftime('%Y / %m / %d')}",
            font=FONT_TITLE,
            bg=BG_SHELL,
            fg=TEXT_PRIMARY,
        ).pack(anchor="w", pady=(s(4), s(8)))
        tk.Label(
            shell,
            text=tr("line_issue_pick_source", self.lang),
            font=FONT_UI,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack(anchor="w", pady=(0, s(10)))

        # --- 시프트 선택 라디오 ---
        shift_row = tk.Frame(shell, bg=BG_SHELL)
        shift_row.pack(fill="x", pady=(0, s(8)))
        tk.Label(
            shift_row,
            text=f"{tr('line_issue_select_shift', self.lang)} :",
            font=FONT_UI_SB,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack(anchor="w")

        self._shift_var = tk.StringVar(value="Morning")
        shift_options = tk.Frame(shift_row, bg=BG_SHELL)
        shift_options.pack(fill="x", pady=(s(4), 0))
        for stype, color in [("Morning", ACCENT_MORNING), ("Night", ACCENT_NIGHT)]:
            tk.Radiobutton(
                shift_options,
                text=shift_display(stype, self.lang),
                variable=self._shift_var,
                value=stype,
                command=self._refresh_slot_list,
                font=FONT_UI_SB,
                bg=BG_SHELL,
                fg=color,
                selectcolor=BG_PANEL_ALT,
                activebackground=BG_SHELL,
                activeforeground=color,
                highlightthickness=0,
                bd=0,
            ).pack(side="left", padx=(0, s(18)))

        # --- 슬롯 리스트 ---
        tk.Label(
            shell,
            text=tr("line_issue_pick_source", self.lang),
            font=FONT_UI,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack(anchor="w", pady=(s(4), s(2)))

        list_frame = tk.Frame(shell, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        list_frame.pack(fill="both", expand=True, pady=(0, s(8)))

        self._slot_listbox = tk.Listbox(
            list_frame,
            font=FONT_UI_LG,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            selectbackground=ACCENT_OK,
            selectforeground=BG_APP,
            activestyle="none",
            bd=0,
            highlightthickness=0,
            exportselection=False,
            height=6,
        )
        self._slot_listbox.pack(fill="both", expand=True, padx=s(4), pady=s(4))

        # --- 상태 메시지 ---
        self._status_lbl = tk.Label(
            shell,
            text="",
            font=FONT_UI,
            bg=BG_SHELL,
            fg=ACCENT_DANGER,
        )
        self._status_lbl.pack(pady=(0, s(4)))

        # --- 생성 버튼 ---
        RoundedButton(
            shell,
            text=f"{tr('line_issue_create', self.lang)}  ->",
            command=self._create_line_issue,
            bg=ACCENT_OK,
            fg=BG_APP,
            font=FONT_UI_SB,
            radius=s(14),
            padx=s(24),
            pady=s(10),
        ).pack(pady=(s(4), s(6)))

        self._refresh_slot_list()

    def _refresh_slot_list(self):
        self._slot_listbox.delete(0, "end")
        self._entries.clear()
        self._status_lbl.config(text="")

        shift = self._shift_var.get()
        entries = list_schedule_entries_with_api(date_obj=self.today, shift_type=shift)
        if not entries:
            self._status_lbl.config(text=tr("line_issue_no_source", self.lang))
            return

        for entry in entries:
            slot = entry["slot_time"] or "(legacy)"
            label = f"{slot}  -  {shift_display(shift, self.lang)}"
            if entry.get("is_line_issue"):
                label += f"  [{tr('line_issue_tag', self.lang)}]"
            self._slot_listbox.insert("end", label)
            self._entries.append(entry)

        self._slot_listbox.selection_set(0)

    def _create_line_issue(self):
        sel = self._slot_listbox.curselection()
        if not sel:
            self._status_lbl.config(text=tr("line_issue_no_source", self.lang))
            return

        source_entry = self._entries[sel[0]]
        shift = self._shift_var.get()
        target_slot = current_slot_time()

        if schedule_exists_with_api(shift, self.today, slot_time=target_slot):
            self._status_lbl.config(text=tr("line_issue_slot_exists", self.lang))
            return

        try:
            meta = make_line_issue_schedule_copy_with_api(
                shift, self.today, source_entry["slot_time"], target_slot
            )
        except FileExistsError:
            self._status_lbl.config(text=tr("line_issue_slot_exists", self.lang))
            return
        except FileNotFoundError:
            self._status_lbl.config(text=tr("line_issue_no_source", self.lang))
            return

        self.destroy()
        # 생성된 라인이슈 스케줄을 바로 편집창으로 열기
        ScheduleWindow(self.parent_win, shift, self.today, self.lang, slot_time=target_slot)

class PinDialog(tk.Toplevel):
    def __init__(self, parent, lang, callback):
        super().__init__(parent)
        self.lang = lang
        self.callback = callback
        self.pin_var = tk.StringVar()
        self._lock_job = None
        self._ui_scale = max(1.0, getattr(parent, "_ui_scale", getattr(parent, "_dpi_scale", 1.0)))
        self._font_scale = max(1.0, getattr(parent, "_font_scale", 1.0))

        self.title(tr("admin_auth", self.lang))
        self.configure(bg=BG_APP)
        self.resizable(False, False)
        self.grab_set()

        def s(value):
            return max(1, int(round(value * self._ui_scale)))

        sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        max_w = max(360, sw - 32)
        max_h = max(560, sh - 32)
        w = min(max_w, max(470, s(470)))
        h = min(max_h, max(700, s(660)))
        px = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        px = max(0, min(sw - w, px))
        py = max(0, min(sh - h, py))
        self.geometry(f"{w}x{h}+{px}+{py}")

        self._chrome = apply_custom_chrome(
            self,
            tr("admin_auth", self.lang),
            bg_title=BG_SHELL,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=False,
            enable_resize=False,
            min_size=(w, h),
        )

        shell_card = RoundedPanel(
            self._chrome.content,
            bg_color=BG_SHELL,
            border_color=BORDER,
            border_width=1,
            radius=s(22),
            padding=s(16),
        )
        outer_pad = s(14)
        shell_card.pack(fill="both", expand=True, padx=outer_pad, pady=outer_pad)
        shell = shell_card.content
        self._pin_shell = shell
        self._pin_shell_card = shell_card
        self._pin_outer_pad = outer_pad

        tk.Label(
            shell,
            text="ADMIN",
            font=(default_display_family(self), _scaled_font_size(33, self._font_scale), "bold"),
            bg=BG_SHELL,
            fg=TEXT_PRIMARY,
        ).pack(pady=(s(4), s(2)))
        tk.Label(
            shell,
            text=tr("enter_pin", self.lang),
            font=FONT_UI_LG,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
        ).pack()

        entry_wrap = RoundedPanel(
            shell,
            bg_color=BG_PANEL_ALT,
            border_color=BORDER,
            border_width=1,
            radius=s(14),
            padding=s(8),
            width=s(250),
            height=s(78),
            canvas_bg=BG_SHELL,
        )
        entry_wrap.pack(pady=s(14))
        self.entry = tk.Entry(
            entry_wrap.content,
            textvariable=self.pin_var,
            show="*",
            font=(default_display_family(self), _scaled_font_size(22, self._font_scale), "bold"),
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            insertbackground=TEXT_PRIMARY,
            relief="flat",
            bd=0,
            highlightthickness=0,
            justify="center",
        )
        self.entry.pack(fill="both", expand=True)
        self.entry.focus()
        self.entry.bind("<Return>", lambda e: self._verify())

        self.error_lbl = tk.Label(
            shell,
            text="",
            font=FONT_UI,
            bg=BG_SHELL,
            fg=ACCENT_DANGER,
        )
        self.error_lbl.pack(pady=(0, s(4)))

        pad = tk.Frame(shell, bg=BG_SHELL)
        pad.pack(pady=(s(8), s(6)))
        keys = [
            ("7", "8", "9"),
            ("4", "5", "6"),
            ("1", "2", "3"),
            ("<-", "0", "OK"),
        ]
        for row_i, row_keys in enumerate(keys):
            for col_i, key in enumerate(row_keys):
                if key == "OK":
                    bg_c, fg_c = ACCENT_OK, BG_APP
                elif key == "<-":
                    bg_c, fg_c = ACCENT_DANGER, BG_APP
                else:
                    bg_c, fg_c = BG_PANEL_ALT, TEXT_PRIMARY

                RoundedButton(
                    pad,
                    text=key,
                    command=lambda x=key: self._key(x),
                    bg=bg_c,
                    fg=fg_c,
                    radius=s(14),
                    font=FONT_KEYPAD,
                    width=s(94),
                    height=s(58),
                ).grid(row=row_i, column=col_i, padx=s(5), pady=s(5))

        self._fit_dialog_to_content(parent, w, h)
        self.after(90, lambda: self._fit_dialog_to_content(parent, w, h))
        self._tick_lock_status()

    def _fit_dialog_to_content(self, parent, min_w, min_h):
        self.update_idletasks()
        need_w = max(min_w, self.winfo_reqwidth() + 8)
        need_h = max(min_h, self.winfo_reqheight() + 8)
        shell = getattr(self, "_pin_shell", None)
        shell_card = getattr(self, "_pin_shell_card", None)
        outer_pad = getattr(self, "_pin_outer_pad", 14)
        if shell is not None and shell_card is not None:
            chrome_h = 42
            panel_pad = (shell_card.padding + shell_card.border_width) * 2
            need_w = max(need_w, shell.winfo_reqwidth() + panel_pad + (outer_pad * 2) + 8)
            need_h = max(need_h, shell.winfo_reqheight() + panel_pad + (outer_pad * 2) + chrome_h)
        sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        need_w = min(need_w, max(360, sw - 32))
        need_h = min(need_h, max(560, sh - 32))
        cur_w = self.winfo_width()
        cur_h = self.winfo_height()
        if need_w > cur_w or need_h > cur_h:
            px = parent.winfo_rootx() + (parent.winfo_width() - need_w) // 2
            py = parent.winfo_rooty() + (parent.winfo_height() - need_h) // 2
            px = max(0, min(sw - need_w, px))
            py = max(0, min(sh - need_h, py))
            self.geometry(f"{need_w}x{need_h}+{px}+{py}")

    def _lock_message(self, seconds_left):
        mm, ss = divmod(max(0, seconds_left), 60)
        return tr("pin_lock_message", self.lang, time=f"{mm:02d}:{ss:02d}")

    def _tick_lock_status(self):
        left = _pin_seconds_left()
        if left > 0:
            self.error_lbl.config(text=self._lock_message(left))
            self.entry.config(state="disabled")
        else:
            self.entry.config(state="normal")

        if self.winfo_exists():
            self._lock_job = self.after(1000, self._tick_lock_status)

    def _key(self, key):
        if _pin_seconds_left() > 0:
            self.error_lbl.config(text=self._lock_message(_pin_seconds_left()))
            return
        if key == "<-":
            self.pin_var.set(self.pin_var.get()[:-1])
        elif key == "OK":
            self._verify()
        else:
            if len(self.pin_var.get()) < 12:
                self.pin_var.set(self.pin_var.get() + key)

    def _verify(self):
        left = _pin_seconds_left()
        if left > 0:
            self.error_lbl.config(text=self._lock_message(left))
            self.pin_var.set("")
            return

        _pin_data, _ = load_data_with_api()
        if verify_admin_pin(_pin_data, self.pin_var.get()):
            _pin_register_success()
            self.destroy()
            self.callback()
        else:
            lock_sec = _pin_register_failure()
            if lock_sec > 0:
                self.error_lbl.config(text=self._lock_message(lock_sec))
            else:
                attempts_left = max(0, PIN_FAIL_LIMIT - _PIN_GUARD["fails"])
                self.error_lbl.config(text=f"{tr('wrong_pin', self.lang)} ({attempts_left})")
            self.pin_var.set("")

    def destroy(self):
        if self._lock_job is not None:
            try:
                self.after_cancel(self._lock_job)
            except Exception:
                pass
            self._lock_job = None
        super().destroy()


class MainWindow(tk.Tk):
    def __init__(self, initial_theme_mode=None):
        super().__init__()
        self._initial_theme_mode = initial_theme_mode if initial_theme_mode in ("dark", "light") else None
        self._dpi_scale = self._detect_dpi_scale()
        self._configure_tk_scaling()
        self._main_size, self._main_min_size, self._ui_scale, self._font_scale = self._responsive_main_metrics()
        _apply_fonts(self, self._font_scale)
        self._refresh_data()
        self.title(tr("app_title", self.lang))
        self.configure(bg=BG_APP)
        self.resizable(True, True)

        w, h = self._main_size
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        self._chrome = apply_custom_chrome(
            self,
            tr("app_title", self.lang),
            bg_title=NAV_BG,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=True,
            enable_maximize=True,
            enable_resize=True,
            min_size=self._main_min_size,
            show_in_taskbar=True,
        )

        self._build()
        self.after(40, self._fit_window_to_content)
        self._start_polling()

    def _detect_dpi_scale(self):
        if sys.platform == "win32":
            try:
                import ctypes

                hwnd = int(self.winfo_id())
                dpi = ctypes.windll.user32.GetDpiForWindow(hwnd)
                if dpi:
                    return max(1.0, dpi / 96.0)
            except Exception:
                pass
        try:
            return max(1.0, float(self.winfo_fpixels("1i")) / 96.0)
        except Exception:
            return 1.0

    def _configure_tk_scaling(self):
        try:
            self.tk.call("tk", "scaling", max(1.0, self._dpi_scale) * (96.0 / 72.0))
        except Exception:
            pass

    def _responsive_main_metrics(self):
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        base_w, base_h = 860, 560
        min_base_w, min_base_h = 820, 520
        max_w = max(640, sw - 48)
        max_h = max(480, sh - 48)
        dpi_w = base_w * self._dpi_scale
        dpi_h = base_h * self._dpi_scale
        screen_w = sw * 0.50
        screen_h = sh * 0.56
        target_w = min(max_w, max(dpi_w, screen_w, base_w))
        target_h = min(max_h, max(dpi_h, screen_h, base_h))
        ui_scale = max(1.0, min(target_w / base_w, target_h / base_h))
        font_scale = max(1.0, ui_scale / max(1.0, self._dpi_scale))
        min_w = min(max_w, max(min_base_w, min_base_w * ui_scale))
        min_h = min(max_h, max(min_base_h, min_base_h * ui_scale))
        return (
            (int(round(target_w)), int(round(target_h))),
            (int(round(min_w)), int(round(min_h))),
            max(1.0, ui_scale),
            max(1.0, font_scale),
        )

    def _s(self, value):
        return max(1, int(round(value * self._ui_scale)))

    def _font(self, size, weight="normal", display=False):
        family = default_display_family(self) if display else default_text_family(self)
        if weight == "bold":
            family = default_semibold_family(self)
        font_size = _scaled_font_size(size, self._font_scale)
        if weight == "normal":
            return (family, font_size)
        return (family, font_size, weight)

    def _refresh_data(self):
        self.data, _src = load_data_with_api()
        if _src == "api_partial":
            print("[API] Startup data partially unavailable; opening with defaults.")
            self.after(200, lambda: popup_ok(
                self, "Data Mapping Pending",
                "API server is connected, but ERP tables or column mappings are not ready yet.\n\nStarting with empty data.",
                kind="info", theme_mode=getattr(self, "theme_mode", DEFAULT_THEME_MODE),
            ))
        elif _src == "api_error":
            # 로드 실패 → 빈 데이터로 진행, 팝업은 창 빌드 후 표시
            self.after(200, lambda: popup_ok(
                self, "Server Error",
                "Failed to load data from server.\nCheck that the API server is running.\n\nStarting with empty data.",
                kind="warning", theme_mode=getattr(self, "theme_mode", DEFAULT_THEME_MODE),
            ))
        self.lang = self.data.get("language", "ko")
        if self._initial_theme_mode in ("dark", "light"):
            self.data["theme"] = self._initial_theme_mode
            self._initial_theme_mode = None
        theme_raw = str(self.data.get("theme", DEFAULT_THEME_MODE)).strip().lower()
        self.theme_mode = _apply_theme(theme_raw)
        if self.data.get("theme") != self.theme_mode:
            self.data["theme"] = self.theme_mode
            try:
                save_data_with_api(self.data)
            except Exception:
                pass

    # ── 자동 폴링 (30초마다 API에서 최신 데이터 갱신) ─────────
    POLL_INTERVAL_MS = 30_000  # 30초

    def _start_polling(self):
        self._poll_job = None
        self._schedule_poll()

    def _schedule_poll(self):
        if self.winfo_exists():
            self._poll_job = self.after(self.POLL_INTERVAL_MS, self._poll_db)

    def _poll_db(self):
        """API 서버에서 최신 workers/supervisors 조회 후 data 갱신."""
        try:
            from api_client import get_client
            client = get_client()
            if client.ping():
                api_workers = client.get_workers()
                api_sups    = client.get_supervisors()
                self.data["workers"]     = api_workers
                self.data["supervisors"] = api_sups
        except Exception:
            pass  # API 꺼져있으면 조용히 무시
        self._schedule_poll()

    def _toggle_theme(self):
        next_mode = "light" if self.theme_mode == "dark" else "dark"
        self.theme_mode = _apply_theme(next_mode)
        self.data["theme"] = self.theme_mode
        try:
            save_data_with_api(self.data)
        except Exception:
            pass
        self._build()

    def _theme_button_text(self):
        if self.theme_mode == "dark":
            return tr("theme_light", self.lang)
        return tr("theme_dark", self.lang)

    def _fit_window_to_content(self):
        self.update_idletasks()
        cur_w = max(1, self.winfo_width())
        cur_h = max(1, self.winfo_height())

        req_w = self.winfo_reqwidth() + 18
        req_h = self.winfo_reqheight() + 20
        min_w = getattr(self._chrome, "min_w", 820)
        min_h = getattr(self._chrome, "min_h", 520)

        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        max_w = max(640, sw - 16)
        max_h = max(480, sh - 16)

        target_w = max(min_w, req_w)
        target_h = max(min_h, req_h)
        new_w = min(target_w, max_w)
        new_h = min(target_h, max_h)

        if abs(new_w - cur_w) < 2 and abs(new_h - cur_h) < 2:
            return

        cx = self.winfo_x() + cur_w // 2
        cy = self.winfo_y() + cur_h // 2
        nx = max(0, min(sw - new_w, cx - new_w // 2))
        ny = max(0, min(sh - new_h, cy - new_h // 2))
        self.geometry(f"{new_w}x{new_h}+{nx}+{ny}")

    def _bind_recursive(self, widget, enter_cb, leave_cb):
        widget.bind("<Enter>", enter_cb)
        widget.bind("<Leave>", leave_cb)
        for child in widget.winfo_children():
            self._bind_recursive(child, enter_cb, leave_cb)

    def _draw_hero(self, _=None):
        return

    def _build_hero_overlays(self):
        return

    def _build(self):
        self.configure(bg=BG_APP)
        self._chrome.set_style(
            bg_title=NAV_BG,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
        )
        self._chrome.set_title(tr("app_title", self.lang))
        for child in self._chrome.content.winfo_children():
            child.destroy()

        shell_card = RoundedPanel(
            self._chrome.content,
            bg_color=BG_SHELL,
            border_color=BORDER,
            border_width=1,
            radius=self._s(22),
            padding=self._s(8),
        )
        shell_card.pack(fill="both", expand=True, padx=self._s(8), pady=self._s(8))
        shell = shell_card.content

        nav = tk.Frame(shell, bg=BG_SHELL)
        nav.pack(fill="x", padx=self._s(MAIN_SECTION_PADX))
        nav.pack_propagate(False)
        nav.configure(height=self._s(CONTROL_ROW_HEIGHT))

        tk.Label(
            nav,
            text=tr("app_title", self.lang),
            font=self._font(12, "bold"),
            bg=BG_SHELL,
            fg=TEXT_PRIMARY,
            padx=self._s(2),
            pady=self._s(2),
        ).pack(side="left")

        nav_right = tk.Frame(nav, bg=BG_SHELL)
        nav_right.pack(side="right")

        RoundedButton(
            nav_right,
            text=self._theme_button_text(),
            command=self._toggle_theme,
            bg=TEXT_PRIMARY if self.theme_mode == "dark" else NAV_PILL,
            fg=BG_APP if self.theme_mode == "dark" else TEXT_PRIMARY,
            font=FONT_UI_SB,
            radius=self._s(9),
            padx=self._s(10),
            pady=self._s(6),
            height=self._s(CONTROL_BUTTON_HEIGHT),
        ).pack(side="right")

        tk.Frame(shell, bg=BORDER, height=1).pack(fill="x", padx=self._s(MAIN_SECTION_PADX), pady=(self._s(8), self._s(8)))

        hero_card = RoundedPanel(
            shell,
            bg_color=BG_PANEL,
            border_color=BORDER,
            border_width=1,
            radius=self._s(18),
            padding=self._s(16),
            height=self._s(148),
            canvas_bg=BG_SHELL,
        )
        hero_card.pack(fill="x", padx=self._s(MAIN_SECTION_PADX))

        hero_title_lbl = tk.Label(
            hero_card.content,
            text=MAIN_HERO_TITLE,
            font=self._font(24, "bold", display=True),
            bg=BG_PANEL,
            fg=HERO_HEAD,
            justify="center",
            anchor="center",
        )
        hero_title_lbl.pack(fill="both", expand=True)

        card_area = tk.Frame(shell, bg=BG_SHELL)
        card_area.pack(fill="x", padx=self._s(MAIN_SECTION_PADX), pady=(self._s(8), self._s(8)))
        card_area.grid_columnconfigure(0, weight=1)
        card_area.grid_columnconfigure(1, weight=1)

        self._shift_card(
            card_area,
            tr("morning_shift", self.lang),
            tr("time_morning", self.lang),
            ACCENT_MORNING,
            "Morning",
        ).grid(row=0, column=0, sticky="ew", padx=(0, self._s(6)))

        self._shift_card(
            card_area,
            tr("night_shift", self.lang),
            tr("time_night", self.lang),
            ACCENT_NIGHT,
            "Night",
        ).grid(row=0, column=1, sticky="ew", padx=(self._s(6), 0))

        tk.Frame(shell, bg=BORDER, height=1).pack(fill="x", padx=self._s(MAIN_SECTION_PADX), pady=(0, self._s(8)))

        bottom = tk.Frame(shell, bg=BG_SHELL)
        bottom.pack(fill="x", padx=self._s(MAIN_SECTION_PADX))
        bottom.pack_propagate(False)
        bottom.configure(height=self._s(CONTROL_ROW_HEIGHT))

        tk.Label(
            bottom,
            text=f"{tr('today', self.lang)} : {datetime.date.today().strftime('%Y / %m / %d')}",
            font=FONT_UI,
            bg=BG_SHELL,
            fg=TEXT_MUTED,
            pady=self._s(2),
        ).pack(side="left")

        bottom_right = tk.Frame(bottom, bg=BG_SHELL)
        bottom_right.pack(side="right")

        RoundedButton(
            bottom_right,
            text=tr("admin", self.lang),
            command=self._open_pin,
            bg=NAV_PILL,
            fg=NAV_TEXT,
            font=FONT_UI_SB,
            radius=self._s(9),
            padx=self._s(10),
            pady=self._s(6),
            height=self._s(CONTROL_BUTTON_HEIGHT),
        ).pack(side="left")

        RoundedButton(
            bottom_right,
            text=tr("history", self.lang),
            command=self._open_history_auth,
            bg=NAV_PILL,
            fg=NAV_TEXT,
            font=FONT_UI_SB,
            radius=self._s(9),
            padx=self._s(10),
            pady=self._s(6),
            height=self._s(CONTROL_BUTTON_HEIGHT),
        ).pack(side="left", padx=(self._s(6), 0))

        RoundedButton(
            bottom_right,
            text=tr("line_issue", self.lang),
            command=self._open_line_issue,
            bg=ACCENT_LINE_CHANGE,
            fg=BG_APP,
            font=FONT_UI_SB,
            radius=self._s(9),
            padx=self._s(10),
            pady=self._s(6),
            height=self._s(CONTROL_BUTTON_HEIGHT),
        ).pack(side="left", padx=(self._s(6), 0))

        self.after(10, self._fit_window_to_content)

    def _shift_card(self, parent, title, subtitle, color, shift_type):
        card = RoundedPanel(
            parent,
            bg_color=BG_PANEL,
            border_color=BORDER,
            border_width=1,
            radius=self._s(20),
            padding=self._s(10),
            height=self._s(176),
            canvas_bg=BG_SHELL,
        )
        shell = card.content
        accent = tk.Frame(shell, bg=color, height=self._s(4))
        accent.pack(fill="x", pady=(0, self._s(8)))
        body = tk.Frame(shell, bg=BG_PANEL)
        body.pack(fill="both", expand=True)
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(0, weight=1)
        body.grid_rowconfigure(4, weight=1)

        tk.Label(
            body,
            text=title,
            font=self._font(14, "bold"),
            bg=BG_PANEL,
            fg=color,
            justify="center",
            anchor="center",
        ).grid(row=1, column=0)
        tk.Label(
            body,
            text=subtitle,
            font=FONT_UI_LG,
            bg=BG_PANEL,
            fg=TEXT_MUTED,
            justify="center",
            anchor="center",
        ).grid(row=2, column=0, pady=(self._s(4), self._s(10)))

        RoundedButton(
            body,
            text=tr("select", self.lang),
            command=lambda: self._open_date(shift_type),
            bg=color,
            fg=BG_APP,
            font=FONT_UI_SB,
            radius=self._s(10),
            padx=self._s(18),
            pady=self._s(6),
        ).grid(row=3, column=0)

        def on_enter(_):
            card.set_style(border_color=color)

        def on_leave(_):
            card.set_style(border_color=BORDER)

        self._bind_recursive(card, on_enter, on_leave)
        return card

    def _open_date(self, shift_type):
        DatePickerDialog(self, shift_type, self.lang, self._go_to_schedule)

    def _go_to_schedule(self, shift_type, date):
        ScheduleWindow(self, shift_type, date, self.lang, slot_time=current_slot_time())

    def _open_pin(self):
        PinDialog(self, self.lang, self._open_admin)

    def _open_history_auth(self):
        PinDialog(self, self.lang, self._open_history)

    def _open_history(self):
        HistoryWindow(self, self.lang, self._open_schedule_direct)

    def _open_schedule_direct(self, shift_type, date_obj, slot_time=None):
        ScheduleWindow(self, shift_type, date_obj, self.lang, slot_time=slot_time)

    def _open_line_issue(self):
        LineIssueDialog(self, self.lang)

    def _open_admin(self):
        admin = AdminWindow(self, initial_data=self.data)
        self.wait_window(admin)
        self._refresh_data()
        self._build()


if __name__ == "__main__":
    _configure_tk_runtime()
    should_continue, initial_theme_mode = _launch_startup_welcome()
    if not should_continue:
        sys.exit(0)
    try:
        app = MainWindow(initial_theme_mode=initial_theme_mode)
        app.mainloop()
    except tk.TclError as exc:
        print("[TK ERROR] Failed to initialize Tk GUI runtime.")
        print(str(exc))
        print(
            "Likely a Tcl/Tk runtime issue in this Python installation. "
            "Repair/Modify Python with Tcl/Tk, or run a packaged exe build."
        )
