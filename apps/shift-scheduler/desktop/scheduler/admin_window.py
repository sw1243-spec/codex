import tkinter as tk
from tkinter import messagebox

from custom_chrome import apply_custom_chrome
from data_store import load_data_with_api, save_data_with_api, set_admin_pin, set_qc_pin, verify_admin_pin, verify_qc_pin
from popup import popup_ok, popup_ask
from font_theme import apply_named_fonts, default_display_family, default_semibold_family, default_text_family
from i18n import LANG_OPTIONS, tr

try:
    import customtkinter as ctk
except ModuleNotFoundError:
    ctk = None


THEME_PALETTES = {
    "dark": {
        "BG_APP": "#0a0c0f",
        "BG_SHELL": "#111418",
        "BG_PANEL": "#171b22",
        "BG_PANEL_ALT": "#20262f",
        "BORDER": "#323a46",
        "TEXT_PRIMARY": "#f2f4f7",
        "TEXT_MUTED": "#a4aebc",
        "ACCENT": "#8ea4bc",
        "ACCENT_OK": "#74b597",
        "ACCENT_EDIT": "#93a4ba",
        "ACCENT_DANGER": "#c9777d",
        "NAV_BG": "#151a21",
        "LIST_SELECT": "#2a323e",
    },
    "light": {
        "BG_APP": "#eceff3",
        "BG_SHELL": "#f6f8fb",
        "BG_PANEL": "#ffffff",
        "BG_PANEL_ALT": "#e7ebf0",
        "BORDER": "#cfd6df",
        "TEXT_PRIMARY": "#1d2530",
        "TEXT_MUTED": "#616d7d",
        "ACCENT": "#657c95",
        "ACCENT_OK": "#3a9273",
        "ACCENT_EDIT": "#6f859f",
        "ACCENT_DANGER": "#b95d67",
        "NAV_BG": "#f8fafc",
        "LIST_SELECT": "#d7dee7",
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
ACCENT = "#8ea4bc"
ACCENT_OK = "#74b597"
ACCENT_EDIT = "#93a4ba"
ACCENT_DANGER = "#c9777d"
NAV_BG = "#151a21"
LIST_SELECT = "#2a323e"

_apply_theme(DEFAULT_THEME_MODE)

LEV_COLORS = {1: "#d4939c", 2: "#d0af83", 3: "#88b79e", 4: "#88b79e"}
SHIFT_OPTIONS = ("Morning", "Night", "Both")
SHIFT_COLOR = {"Morning": "#c8a26f", "Night": "#93a4ba", "Both": "#74b597"}
SPECIAL_COLUMN_SKILLS = ("Rework", "Damper")
WORKER_ONLY_SKILLS = ("Line Leader",)
WORKER_EXTRA_SKILLS = SPECIAL_COLUMN_SKILLS + WORKER_ONLY_SKILLS


def _op_color(op_name, ops):
    palette = ["#c9777d", "#c8a26f", "#d0bf80", "#74b597", "#93a4ba", "#8b93a3", "#a791b4", "#b88ea4"]
    if op_name in ops:
        return palette[ops.index(op_name) % len(palette)]
    return "#8a919d"


class AdminWindow(tk.Toplevel):
    def __init__(self, parent, initial_data: dict | None = None):
        super().__init__(parent)
        self.parent = parent

        if ctk is None:
            self.withdraw()
            messagebox.showerror(
                "Missing Dependency",
                "customtkinter is not installed.\nRun: pip install customtkinter",
                parent=parent,
            )
            self.destroy()
            return

        if initial_data is not None:
            import copy
            self.data = copy.deepcopy(initial_data)
        else:
            self.data, _load_src = load_data_with_api()
        self.lang = self.data.get("language", "ko")
        self.theme_mode = _apply_theme(str(self.data.get("theme", DEFAULT_THEME_MODE)).strip().lower())
        ctk.set_appearance_mode("dark" if self.theme_mode == "dark" else "light")
        ctk.set_default_color_theme("blue")
        apply_named_fonts(self)
        self.font_text = default_text_family(self)
        self.font_display = default_display_family(self)
        self.font_semibold = default_semibold_family(self)
        self._normalize_data()

        self.title(tr("admin_settings", self.lang))
        self.configure(bg=BG_APP)
        try:
            self.attributes("-alpha", 1.0)
        except Exception:
            pass
        self.geometry(self._center_geometry(1160, 820))
        self.minsize(980, 680)
        self.resizable(True, True)
        self.grab_set()
        self._chrome = apply_custom_chrome(
            self,
            tr("admin_settings", self.lang),
            bg_title=NAV_BG,
            bg_body=BG_APP,
            fg_title=TEXT_PRIMARY,
            border=BORDER,
            close_hover=ACCENT_DANGER,
            enable_minimize=True,
            enable_maximize=True,
            enable_resize=True,
            min_size=(980, 680),
        )

        self.selected_worker_id = None
        self.selected_op_idx = None
        self.selected_line_idx = None
        self.selected_supervisor_idx = None
        self._people_modified = False  # workers 또는 supervisors 변경 여부

        self._build_ui()
        self._refresh_workers_list()
        self._refresh_supervisors_list()
        self._refresh_lines_list()
        self._refresh_matrix()

    def _center_geometry(self, w, h):
        px = self.parent.winfo_rootx() + (self.parent.winfo_width() - w) // 2
        py = self.parent.winfo_rooty() + (self.parent.winfo_height() - h) // 2
        return f"{w}x{h}+{px}+{py}"

    def _ctk_font(self, size, weight="normal", display=False):
        family = self.font_display if display else self.font_text
        if weight == "bold":
            family = self.font_semibold
        return ctk.CTkFont(family=family, size=size, weight=weight)

    def _shift_label_from_value(self, shift_value):
        if shift_value == "Morning":
            return tr("morning_shift", self.lang)
        if shift_value == "Night":
            return tr("night_shift", self.lang)
        return tr("both", self.lang)

    def _shift_value_from_label(self, label):
        value = str(label or "").strip()
        if value in (tr("morning_shift", self.lang), "Morning Shift A"):
            return "Morning"
        if value in (tr("night_shift", self.lang), "Night Shift B"):
            return "Night"
        return "Both"

    def _shift_menu_values(self):
        return [
            self._shift_label_from_value("Morning"),
            self._shift_label_from_value("Night"),
            self._shift_label_from_value("Both"),
        ]

    def _role_label_from_value(self, role_value):
        if role_value == "quality":
            return tr("role_quality", self.lang)
        if role_value == "production":
            return tr("role_production", self.lang)
        return tr("role_site", self.lang)

    def _role_value_from_label(self, label):
        value = str(label or "").strip()
        if value == tr("role_quality", self.lang):
            return "quality"
        if value == tr("role_production", self.lang):
            return "production"
        return "site"

    def _role_menu_values(self):
        return [
            self._role_label_from_value("site"),
            self._role_label_from_value("quality"),
            self._role_label_from_value("production"),
        ]

    def _display_role_label(self, role):
        if role == "quality":
            return "Q"
        if role == "production":
            return "P"
        return "S"

    def _normalize_data(self):
        self.data.setdefault("workers", [])
        self.data.setdefault("supervisors", [])
        self.data.setdefault("ops", [])
        self.data.setdefault("lines", [])
        self.data.setdefault("language", "ko")
        if not self.data.get("admin_pin_hash") or not self.data.get("admin_pin_salt"):
            set_admin_pin(self.data, "1234")
        self.data.pop("admin_pin", None)

        # Rework/Damper are independent column skills, not OP row headers.
        special_set = {name.lower() for name in SPECIAL_COLUMN_SKILLS}
        self.data["ops"] = [op for op in self.data["ops"] if str(op).strip().lower() not in special_set]
        line_lowers = {str(line).strip().lower() for line in self.data["lines"]}
        for special in SPECIAL_COLUMN_SKILLS:
            if special.lower() not in line_lowers:
                self.data["lines"].append(special)
                line_lowers.add(special.lower())

        seen_ids = set()
        next_id = 1
        norm = []
        for w in self.data["workers"]:
            if not isinstance(w, dict):
                continue
            name = str(w.get("name", "")).strip()
            if not name:
                continue
            try:
                lev = int(w.get("lev", 1))
            except Exception:
                lev = 1
            lev = max(1, min(4, lev))
            shift = w.get("shift", "Morning")
            if shift not in ("Morning", "Night", "Both"):
                shift = "Morning"
            wid = w.get("id")
            if not isinstance(wid, int) or wid <= 0 or wid in seen_ids:
                while next_id in seen_ids:
                    next_id += 1
                wid = next_id
            seen_ids.add(wid)
            ops = {}
            if isinstance(w.get("ops"), dict):
                for k, v in w["ops"].items():
                    key = str(k).strip()
                    if not key:
                        continue
                    try:
                        lv = int(v)
                    except Exception:
                        continue
                    if 1 <= lv <= 4:
                        ops[key] = lv
            norm.append({"id": wid, "name": name, "lev": lev, "shift": shift, "ops": ops})
        self.data["workers"] = norm

        clean_supervisors = []
        seen = set()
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
            if shift not in ("Morning", "Night", "Both"):
                shift = "Both"
            if role not in ("site", "quality", "production"):
                role = "site"
            key = name.lower()
            if key in seen:
                continue
            seen.add(key)
            clean_supervisors.append({"name": name, "shift": shift, "role": role})
        self.data["supervisors"] = clean_supervisors

    def _build_ui(self):
        root = ctk.CTkFrame(self._chrome.content, fg_color=BG_APP)
        root.pack(fill="both", expand=True, padx=20, pady=16)
        root.grid_rowconfigure(1, weight=1)
        root.grid_columnconfigure(0, weight=1)

        header = ctk.CTkFrame(root, fg_color=BG_PANEL, corner_radius=0)
        header.grid(row=0, column=0, sticky="ew")
        ctk.CTkLabel(header, text=tr("admin_settings", self.lang), font=self._ctk_font(22, "bold", display=True)).pack(side="left", padx=16, pady=12)
        ctk.CTkButton(
            header,
            text=tr("save_close", self.lang),
            width=130,
            fg_color="transparent",
            border_width=2,
            border_color=ACCENT,
            text_color=ACCENT,
            hover_color=ACCENT_EDIT,
            font=self._ctk_font(13, "bold"),
            command=self._save_close,
        ).pack(side="right", padx=16, pady=12)

        try:
            from pathlib import Path as _Path
            _logo_path = _Path(__file__).resolve().parents[1] / "assets" / "icons" / "brand_logo_icon.png"
            if _logo_path.exists():
                _raw = tk.PhotoImage(file=str(_logo_path))
                self._brand_logo_img = _raw.subsample(7, 7)
                tk.Label(
                    header,
                    image=self._brand_logo_img,
                    bg=BG_PANEL,
                    borderwidth=0,
                ).pack(side="right", padx=(0, 12), pady=12)
        except Exception as e:
            print(f"[Logo] 로드 실패: {e}")

        self.tabs = ctk.CTkTabview(
            root,
            fg_color=BG_PANEL,
            segmented_button_fg_color=BG_APP,
            segmented_button_selected_color=BG_PANEL_ALT,
            segmented_button_selected_hover_color=LIST_SELECT,
            segmented_button_unselected_color=BG_APP,
            segmented_button_unselected_hover_color=BG_PANEL_ALT,
            text_color=TEXT_PRIMARY,
            text_color_disabled=TEXT_MUTED,
            command=self._on_tab_change,
        )
        self.tabs.grid(row=1, column=0, sticky="nsew")

        self.tab_workers = self.tabs.add(tr("workers_tab", self.lang))
        self.tab_supervisors = self.tabs.add(tr("supervisors_tab", self.lang))
        self.tab_lines = self.tabs.add(tr("lines_tab", self.lang))
        self.tab_ops = self.tabs.add(tr("ops_tab", self.lang))
        self.tab_history = self.tabs.add("Matrix History")
        self.tab_settings = self.tabs.add(tr("settings_tab", self.lang))

        for tab in (self.tab_workers, self.tab_supervisors, self.tab_lines, self.tab_ops, self.tab_history):
            tab.grid_rowconfigure(0, weight=1)
            tab.grid_columnconfigure(0, weight=1)

        self._build_workers_tab()
        self._build_supervisors_tab()
        self._build_lines_tab()
        self._build_operations_tab()
        self._build_history_tab()
        self._build_settings_tab()

    def _build_workers_tab(self):
        wrap = ctk.CTkFrame(self.tab_workers, fg_color=BG_PANEL)
        wrap.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)

        left = ctk.CTkFrame(wrap, fg_color=BG_PANEL)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left.grid_rowconfigure(2, weight=1)
        left.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(left, text=tr("registered_workers", self.lang), font=self._ctk_font(16, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 8))
        self.worker_search = tk.StringVar()
        self.worker_search.trace_add("write", lambda *_: self._refresh_workers_list())
        ctk.CTkEntry(left, textvariable=self.worker_search, placeholder_text=tr("registered_workers", self.lang)).grid(row=1, column=0, sticky="ew", pady=(0, 6))

        list_box = tk.Frame(left, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        list_box.grid(row=2, column=0, sticky="nsew")
        list_box.grid_rowconfigure(0, weight=1)
        list_box.grid_columnconfigure(0, weight=1)
        self.worker_listbox = tk.Listbox(
            list_box,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            selectbackground=LIST_SELECT,
            activestyle="none",
            borderwidth=0,
            highlightthickness=0,
            font=(self.font_text, 10),
        )
        self.worker_listbox.grid(row=0, column=0, sticky="nsew")
        wsb = tk.Scrollbar(list_box, command=self.worker_listbox.yview)
        wsb.grid(row=0, column=1, sticky="ns")
        self.worker_listbox.configure(yscrollcommand=wsb.set)
        self.worker_listbox.bind("<ButtonRelease-1>", self._on_worker_select)
        self.worker_listbox.bind("<Return>", self._on_worker_select)
        self.worker_index_map = []

        # Scrollable detail panel prevents clipping on smaller windows / display scaling.
        right = ctk.CTkScrollableFrame(wrap, fg_color=BG_PANEL_ALT, width=380, corner_radius=8)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        pad = {"padx": 12, "sticky": "ew"}

        ctk.CTkLabel(right, text=tr("worker_info", self.lang), font=self._ctk_font(16, "bold")).grid(row=0, column=0, **pad, pady=(12, 8))
        self.worker_name_var = tk.StringVar()
        self.worker_shift_label_var = tk.StringVar(value=tr("morning_shift", self.lang))
        ctk.CTkLabel(right, text=tr("name", self.lang), text_color=TEXT_MUTED).grid(row=1, column=0, **pad, pady=(0, 2))
        ctk.CTkEntry(right, textvariable=self.worker_name_var).grid(row=2, column=0, **pad, pady=(0, 8))
        ctk.CTkLabel(right, text=tr("shift", self.lang), text_color=TEXT_MUTED).grid(row=3, column=0, **pad, pady=(0, 2))
        ctk.CTkOptionMenu(
            right,
            values=self._shift_menu_values(),
            variable=self.worker_shift_label_var,
        ).grid(row=4, column=0, **pad, pady=(0, 8))

        ctk.CTkLabel(right, text=tr("assigned_ops_lev", self.lang), text_color=TEXT_MUTED).grid(row=5, column=0, **pad, pady=(0, 2))
        self.ops_editor = ctk.CTkFrame(right, fg_color="transparent")
        self.ops_editor.grid(row=6, column=0, **pad, pady=(0, 4))
        self.ops_editor.grid_columnconfigure(0, weight=1)
        ctl = ctk.CTkFrame(right, fg_color="transparent")
        ctl.grid(row=7, column=0, **pad, pady=(0, 8))
        ctk.CTkButton(ctl, text=tr("all", self.lang), width=44, fg_color="transparent", text_color=ACCENT, command=self._select_all_worker_ops).pack(side="left", padx=(0, 4))
        ctk.CTkButton(ctl, text=tr("clear", self.lang), width=58, fg_color="transparent", text_color=ACCENT_DANGER, command=self._clear_all_worker_ops).pack(side="left")

        btns = ctk.CTkFrame(right, fg_color="transparent")
        btns.grid(row=8, column=0, **pad, pady=(0, 12))
        btns.grid_columnconfigure(0, weight=1)
        ctk.CTkButton(btns, text=tr("add", self.lang), fg_color=ACCENT_OK, command=self._add_worker).grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ctk.CTkButton(btns, text=tr("edit", self.lang), fg_color=ACCENT_EDIT, command=self._edit_worker).grid(row=1, column=0, sticky="ew", pady=(0, 6))
        ctk.CTkButton(btns, text=tr("delete", self.lang), fg_color=ACCENT_DANGER, command=self._delete_worker).grid(row=2, column=0, sticky="ew")

        self.op_var_map = {}
        self._rebuild_ops_editor()

    def _build_supervisors_tab(self):
        wrap = ctk.CTkFrame(self.tab_supervisors, fg_color=BG_PANEL)
        wrap.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)

        left = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(left, text=tr("supervisors_tab", self.lang), font=self._ctk_font(16, "bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 8)
        )

        box = tk.Frame(left, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        box.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        box.grid_rowconfigure(0, weight=1)
        box.grid_columnconfigure(0, weight=1)
        self.supervisor_listbox = tk.Listbox(
            box,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            selectbackground=LIST_SELECT,
            activestyle="none",
            borderwidth=0,
            highlightthickness=0,
            font=(self.font_text, 11),
        )
        self.supervisor_listbox.grid(row=0, column=0, sticky="nsew")
        ssb = tk.Scrollbar(box, command=self.supervisor_listbox.yview)
        ssb.grid(row=0, column=1, sticky="ns")
        self.supervisor_listbox.configure(yscrollcommand=ssb.set)
        self.supervisor_listbox.bind("<<ListboxSelect>>", self._on_supervisor_select)

        right = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8, width=320)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_propagate(False)
        right.configure(width=320)

        pad = {"padx": 12, "sticky": "ew"}
        ctk.CTkLabel(right, text=tr("supervisor_details", self.lang), font=self._ctk_font(16, "bold")).grid(
            row=0, column=0, **pad, pady=(12, 8)
        )
        self.new_supervisor_var = tk.StringVar()
        self.edit_supervisor_var = tk.StringVar()
        self.new_supervisor_shift_var = tk.StringVar(value="Both")
        self.edit_supervisor_shift_var = tk.StringVar(value="Both")
        self.new_supervisor_role_var = tk.StringVar(value="site")
        self.edit_supervisor_role_var = tk.StringVar(value="site")

        ctk.CTkLabel(right, text=tr("new_supervisor", self.lang), text_color=TEXT_MUTED).grid(row=1, column=0, **pad, pady=(0, 2))
        ctk.CTkEntry(right, textvariable=self.new_supervisor_var, placeholder_text=tr("name", self.lang)).grid(
            row=2, column=0, **pad, pady=(0, 6)
        )
        self.new_supervisor_shift_menu = ctk.CTkOptionMenu(
            right,
            values=self._shift_menu_values(),
            command=lambda v: self.new_supervisor_shift_var.set(self._shift_value_from_label(v)),
        )
        self.new_supervisor_shift_menu.grid(row=3, column=0, **pad, pady=(0, 6))
        self.new_supervisor_shift_menu.set(self._shift_label_from_value("Both"))
        ctk.CTkLabel(right, text=tr("supervisor_role", self.lang), text_color=TEXT_MUTED).grid(
            row=4, column=0, **pad, pady=(0, 2)
        )
        self.new_supervisor_role_menu = ctk.CTkOptionMenu(
            right,
            values=self._role_menu_values(),
            command=lambda v: self.new_supervisor_role_var.set(self._role_value_from_label(v)),
        )
        self.new_supervisor_role_menu.grid(row=5, column=0, **pad, pady=(0, 8))
        self.new_supervisor_role_menu.set(self._role_label_from_value("site"))

        ctk.CTkLabel(right, text=tr("edit_selected", self.lang), text_color=TEXT_MUTED).grid(row=6, column=0, **pad, pady=(0, 2))
        ctk.CTkEntry(right, textvariable=self.edit_supervisor_var).grid(row=7, column=0, **pad, pady=(0, 6))
        self.edit_supervisor_shift_menu = ctk.CTkOptionMenu(
            right,
            values=self._shift_menu_values(),
            command=lambda v: self.edit_supervisor_shift_var.set(self._shift_value_from_label(v)),
        )
        self.edit_supervisor_shift_menu.grid(row=8, column=0, **pad, pady=(0, 6))
        self.edit_supervisor_shift_menu.set(self._shift_label_from_value("Both"))
        self.edit_supervisor_role_menu = ctk.CTkOptionMenu(
            right,
            values=self._role_menu_values(),
            command=lambda v: self.edit_supervisor_role_var.set(self._role_value_from_label(v)),
        )
        self.edit_supervisor_role_menu.grid(row=9, column=0, **pad, pady=(0, 10))
        self.edit_supervisor_role_menu.set(self._role_label_from_value("site"))

        ctk.CTkButton(right, text=tr("add", self.lang), fg_color=ACCENT_OK, command=self._add_supervisor).grid(
            row=10, column=0, **pad, pady=(0, 6)
        )
        ctk.CTkButton(right, text=tr("edit", self.lang), fg_color=ACCENT_EDIT, command=self._edit_supervisor).grid(
            row=11, column=0, **pad, pady=(0, 6)
        )
        ctk.CTkButton(right, text=tr("delete", self.lang), fg_color=ACCENT_DANGER, command=self._delete_supervisor).grid(
            row=12, column=0, **pad, pady=(0, 12)
        )

    def _build_lines_tab(self):
        wrap = ctk.CTkFrame(self.tab_lines, fg_color=BG_PANEL)
        wrap.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_columnconfigure(1, weight=1)

        # Left: column headers (Line 1, Line 2, ...).
        left = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(left, text=tr("column_headers", self.lang), font=self._ctk_font(16, "bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 8)
        )

        line_box = tk.Frame(left, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        line_box.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 8))
        line_box.grid_rowconfigure(0, weight=1)
        line_box.grid_columnconfigure(0, weight=1)
        self.lines_listbox = tk.Listbox(
            line_box,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            selectbackground=LIST_SELECT,
            activestyle="none",
            borderwidth=0,
            highlightthickness=0,
            font=(self.font_text, 11),
        )
        self.lines_listbox.grid(row=0, column=0, sticky="nsew")
        lsb = tk.Scrollbar(line_box, command=self.lines_listbox.yview)
        lsb.grid(row=0, column=1, sticky="ns")
        self.lines_listbox.configure(yscrollcommand=lsb.set)
        self.lines_listbox.bind("<<ListboxSelect>>", self._on_line_select)

        left_ctrl = ctk.CTkFrame(left, fg_color="transparent")
        left_ctrl.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 12))
        left_ctrl.grid_columnconfigure(0, weight=1)
        self.new_line_var = tk.StringVar()
        self.edit_line_var = tk.StringVar()
        ctk.CTkLabel(left_ctrl, text=tr("new_line_name", self.lang), text_color=TEXT_MUTED).grid(row=0, column=0, sticky="w", pady=(0, 2))
        ctk.CTkEntry(left_ctrl, textvariable=self.new_line_var, placeholder_text=tr("new_line_name", self.lang)).grid(row=1, column=0, sticky="ew", pady=(0, 6))
        ctk.CTkLabel(left_ctrl, text=tr("edit_selected", self.lang), text_color=TEXT_MUTED).grid(row=2, column=0, sticky="w", pady=(0, 2))
        ctk.CTkEntry(left_ctrl, textvariable=self.edit_line_var).grid(row=3, column=0, sticky="ew", pady=(0, 8))
        ctk.CTkButton(left_ctrl, text=tr("add_line", self.lang), fg_color=ACCENT_OK, command=self._add_line_header).grid(row=4, column=0, sticky="ew", pady=(0, 4))
        ctk.CTkButton(left_ctrl, text=tr("edit_line", self.lang), fg_color=ACCENT_EDIT, command=self._edit_line_header).grid(row=5, column=0, sticky="ew", pady=(0, 4))
        ctk.CTkButton(left_ctrl, text=tr("delete_line", self.lang), fg_color=ACCENT_DANGER, command=self._delete_line_header).grid(row=6, column=0, sticky="ew")

        # Right: row headers (OP rows).
        right = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8)
        right.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        right.grid_rowconfigure(1, weight=1)
        right.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(right, text=tr("row_headers", self.lang), font=self._ctk_font(16, "bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 8)
        )

        op_box = tk.Frame(right, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        op_box.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 8))
        op_box.grid_rowconfigure(0, weight=1)
        op_box.grid_columnconfigure(0, weight=1)
        self.ops_listbox = tk.Listbox(
            op_box,
            bg=BG_PANEL_ALT,
            fg=TEXT_PRIMARY,
            selectbackground=LIST_SELECT,
            activestyle="none",
            borderwidth=0,
            highlightthickness=0,
            font=(self.font_text, 11),
        )
        self.ops_listbox.grid(row=0, column=0, sticky="nsew")
        osb = tk.Scrollbar(op_box, command=self.ops_listbox.yview)
        osb.grid(row=0, column=1, sticky="ns")
        self.ops_listbox.configure(yscrollcommand=osb.set)
        self.ops_listbox.bind("<<ListboxSelect>>", self._on_op_select)

        right_ctrl = ctk.CTkFrame(right, fg_color="transparent")
        right_ctrl.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 12))
        right_ctrl.grid_columnconfigure(0, weight=1)
        self.new_op_var = tk.StringVar()
        self.edit_op_var = tk.StringVar()
        ctk.CTkLabel(right_ctrl, text=tr("new_op_name", self.lang), text_color=TEXT_MUTED).grid(row=0, column=0, sticky="w", pady=(0, 2))
        ctk.CTkEntry(right_ctrl, textvariable=self.new_op_var, placeholder_text=tr("new_op_name", self.lang)).grid(row=1, column=0, sticky="ew", pady=(0, 6))
        ctk.CTkLabel(right_ctrl, text=tr("edit_selected", self.lang), text_color=TEXT_MUTED).grid(row=2, column=0, sticky="w", pady=(0, 2))
        ctk.CTkEntry(right_ctrl, textvariable=self.edit_op_var).grid(row=3, column=0, sticky="ew", pady=(0, 8))
        ctk.CTkButton(right_ctrl, text=tr("add_op", self.lang), fg_color=ACCENT_OK, command=self._add_op_line).grid(row=4, column=0, sticky="ew", pady=(0, 4))
        ctk.CTkButton(right_ctrl, text=tr("edit_op", self.lang), fg_color=ACCENT_EDIT, command=self._edit_op_line).grid(row=5, column=0, sticky="ew", pady=(0, 4))
        ctk.CTkButton(right_ctrl, text=tr("delete_op", self.lang), fg_color=ACCENT_DANGER, command=self._delete_op_line).grid(row=6, column=0, sticky="ew")

    def _build_operations_tab(self):
        wrap = ctk.CTkFrame(self.tab_ops, fg_color=BG_PANEL)
        wrap.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        wrap.grid_rowconfigure(1, weight=1)
        wrap.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(wrap, text=tr("matrix_title", self.lang), font=self._ctk_font(16, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 8))
        table_shell = tk.Frame(wrap, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        table_shell.grid(row=1, column=0, sticky="nsew")
        table_shell.grid_rowconfigure(0, weight=1)
        table_shell.grid_columnconfigure(0, weight=1)

        self.matrix_canvas = tk.Canvas(table_shell, bg=BG_PANEL_ALT, highlightthickness=0)
        self.matrix_table = tk.Frame(self.matrix_canvas, bg=BG_PANEL_ALT)
        self.matrix_canvas_window = self.matrix_canvas.create_window((0, 0), window=self.matrix_table, anchor="nw")
        y_scroll = tk.Scrollbar(table_shell, orient="vertical", command=self.matrix_canvas.yview)
        x_scroll = tk.Scrollbar(table_shell, orient="horizontal", command=self.matrix_canvas.xview)
        self.matrix_canvas.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.matrix_canvas.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        self.matrix_table.bind("<Configure>", self._sync_matrix_scrollregion)

    def _sync_matrix_scrollregion(self, _event=None):
        if not hasattr(self, "matrix_canvas"):
            return
        self.matrix_canvas.configure(scrollregion=self.matrix_canvas.bbox("all"))

    def _build_settings_tab(self):
        wrap = ctk.CTkFrame(self.tab_settings, fg_color=BG_PANEL)
        wrap.pack(fill="both", expand=True, padx=8, pady=8)
        ctk.CTkLabel(wrap, text=tr("settings_tab", self.lang), font=self._ctk_font(16, "bold")).pack(anchor="w", pady=(0, 8))
        panel = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8)
        panel.pack(fill="x")
        ctk.CTkLabel(panel, text=tr("admin_pin", self.lang), font=self._ctk_font(13, "bold")).pack(anchor="w", padx=14, pady=(12, 6))
        self.pin_current_var = tk.StringVar()
        self.pin_new_var = tk.StringVar()
        ctk.CTkEntry(panel, textvariable=self.pin_current_var, show="*", placeholder_text=tr("current_pin", self.lang)).pack(fill="x", padx=14, pady=(0, 6))
        ctk.CTkEntry(panel, textvariable=self.pin_new_var, show="*", placeholder_text=tr("new_pin", self.lang)).pack(fill="x", padx=14, pady=(0, 10))
        ctk.CTkLabel(panel, text=tr("qc_pin", self.lang), font=self._ctk_font(13, "bold")).pack(anchor="w", padx=14, pady=(0, 6))
        self.qc_pin_current_var = tk.StringVar()
        self.qc_pin_new_var = tk.StringVar()
        ctk.CTkEntry(panel, textvariable=self.qc_pin_current_var, show="*", placeholder_text=tr("current_qc_pin", self.lang)).pack(fill="x", padx=14, pady=(0, 6))
        ctk.CTkEntry(panel, textvariable=self.qc_pin_new_var, show="*", placeholder_text=tr("new_qc_pin", self.lang)).pack(fill="x", padx=14, pady=(0, 10))
        ctk.CTkLabel(panel, text=tr("language", self.lang), font=self._ctk_font(13, "bold")).pack(anchor="w", padx=14, pady=(0, 6))
        self.lang_var = tk.StringVar(value=self.data.get("language", "ko"))
        row = ctk.CTkFrame(panel, fg_color="transparent")
        row.pack(anchor="w", padx=14, pady=(0, 14))
        label_map = {"ko": tr("korean", self.lang), "en": tr("english", self.lang), "es": tr("spanish", self.lang)}
        for code, _ in LANG_OPTIONS:
            ctk.CTkRadioButton(row, text=label_map.get(code, code.upper()), variable=self.lang_var, value=code).pack(side="left", padx=(0, 12))

    def _collect_worker_form(self):
        name = self.worker_name_var.get().strip()
        if not name:
            return None
        shift_label = self.worker_shift_label_var.get()
        shift_value = self._shift_value_from_label(shift_label)
        ops = {}
        for op_name, payload in self.op_var_map.items():
            enabled_var, lev_var = payload
            if enabled_var.get():
                try:
                    lv = int(lev_var.get())
                except Exception:
                    lv = 4
                ops[op_name] = max(1, min(4, lv))
        lev = max(ops.values(), default=1)
        return {"name": name, "shift": shift_value, "lev": lev, "ops": ops}

    def _next_worker_id(self):
        ids = [w.get("id", 0) for w in self.data["workers"] if isinstance(w.get("id"), int)]
        return max(ids, default=0) + 1

    def _name_exists(self, name, exclude_id=None):
        low = name.lower()
        for w in self.data["workers"]:
            if exclude_id is not None and w.get("id") == exclude_id:
                continue
            if str(w.get("name", "")).strip().lower() == low:
                return True
        return False

    def _worker_skill_names(self):
        skill_names = list(self.data["ops"])
        for special in WORKER_EXTRA_SKILLS:
            if special not in skill_names:
                skill_names.append(special)
        return skill_names

    def _rebuild_ops_editor(self):
        for child in self.ops_editor.winfo_children():
            child.destroy()
        self.op_var_map = {}
        skill_names = self._worker_skill_names()

        for row, op_name in enumerate(skill_names):
            f = ctk.CTkFrame(self.ops_editor, fg_color="transparent")
            f.grid(row=row, column=0, sticky="ew", pady=1)
            f.grid_columnconfigure(1, weight=1)
            enabled = tk.BooleanVar(value=False)
            level = tk.StringVar(value="4")
            chk = ctk.CTkCheckBox(f, text="", variable=enabled, width=24)
            chk.grid(row=0, column=0, padx=(0, 4))
            if op_name in WORKER_EXTRA_SKILLS:
                label_color = ACCENT_EDIT
            else:
                label_color = _op_color(op_name, self.data["ops"])
            ctk.CTkLabel(f, text=op_name, text_color=label_color).grid(row=0, column=1, sticky="w")
            ctk.CTkOptionMenu(f, values=["1", "2", "3", "4"], variable=level, width=56).grid(row=0, column=2, padx=(6, 0))
            self.op_var_map[op_name] = (enabled, level)

    def _select_all_worker_ops(self):
        for enabled, _ in self.op_var_map.values():
            enabled.set(True)

    def _clear_all_worker_ops(self):
        for enabled, _ in self.op_var_map.values():
            enabled.set(False)

    def _refresh_workers_list(self):
        self.worker_listbox.delete(0, "end")
        self.worker_index_map = []
        q = self.worker_search.get().strip().lower()
        selected_list_index = None
        for i, worker in enumerate(self.data["workers"]):
            if q and q not in worker["name"].lower():
                continue
            shift_label = self._shift_label_from_value(worker.get("shift", "Morning"))
            text = f"{worker['name']}   [{shift_label}]"
            self.worker_listbox.insert("end", text)
            self.worker_index_map.append(i)
            if self.selected_worker_id is not None and worker.get("id") == self.selected_worker_id:
                selected_list_index = len(self.worker_index_map) - 1
        if selected_list_index is not None:
            self.worker_listbox.selection_clear(0, "end")
            self.worker_listbox.selection_set(selected_list_index)
            self.worker_listbox.see(selected_list_index)

    def _on_worker_select(self, _event):
        sel = self.worker_listbox.curselection()
        if not sel:
            return
        idx = self.worker_index_map[sel[0]]
        worker = self.data["workers"][idx]
        self.selected_worker_id = worker["id"]
        self.worker_name_var.set(worker["name"])
        self.worker_shift_label_var.set(self._shift_label_from_value(worker.get("shift", "Morning")))
        expected = self._worker_skill_names()
        if list(self.op_var_map.keys()) != expected:
            self._rebuild_ops_editor()
        else:
            self._clear_all_worker_ops()
        for op_name, lv in worker.get("ops", {}).items():
            if op_name in self.op_var_map:
                enabled, level = self.op_var_map[op_name]
                enabled.set(True)
                level.set(str(lv))

    def _add_worker(self):
        payload = self._collect_worker_form()
        if not payload:
            return
        if self._name_exists(payload["name"]):
            popup_ok(self, tr("duplicate", self.lang),
                     tr("already_exists", self.lang, name=payload["name"]),
                     kind="warning", theme_mode=self.theme_mode)
            return
        payload["id"] = self._next_worker_id()
        self.data["workers"].append(payload)
        self.selected_worker_id = payload["id"]
        self._people_modified = True
        self._refresh_workers_list()
        self._refresh_matrix()

    def _edit_worker(self):
        if self.selected_worker_id is None:
            return
        payload = self._collect_worker_form()
        if not payload:
            return
        if self._name_exists(payload["name"], exclude_id=self.selected_worker_id):
            popup_ok(self, tr("duplicate", self.lang),
                     tr("already_exists", self.lang, name=payload["name"]),
                     kind="warning", theme_mode=self.theme_mode)
            return
        for w in self.data["workers"]:
            if w.get("id") == self.selected_worker_id:
                w.update(payload)
                break
        self._people_modified = True
        self._refresh_workers_list()
        self._refresh_matrix()

    def _delete_worker(self):
        if self.selected_worker_id is None:
            return
        self.data["workers"] = [w for w in self.data["workers"] if w.get("id") != self.selected_worker_id]
        self.selected_worker_id = None
        self.worker_name_var.set("")
        self.worker_shift_label_var.set(self._shift_label_from_value("Morning"))
        self._people_modified = True
        self._rebuild_ops_editor()
        self._refresh_workers_list()
        self._refresh_matrix()

    def _normalize_supervisor_name(self, value):
        return str(value).strip()

    def _display_shift_label(self, shift):
        if shift == "Morning":
            return "A"
        if shift == "Night":
            return "B"
        return "A+B"

    def _shift_from_menu_label(self, label):
        return self._shift_value_from_label(label)

    def _menu_label_from_shift(self, shift):
        return self._shift_label_from_value(shift)

    def _refresh_supervisors_list(self):
        if not hasattr(self, "supervisor_listbox"):
            return
        self.supervisor_listbox.delete(0, "end")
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
            self.supervisor_listbox.insert(
                "end",
                f"{name}   [{self._display_shift_label(shift)} | {self._display_role_label(role)}]",
            )

    def _on_supervisor_select(self, _event):
        sel = self.supervisor_listbox.curselection()
        if not sel:
            return
        self.selected_supervisor_idx = sel[0]
        item = self.data["supervisors"][self.selected_supervisor_idx]
        if isinstance(item, dict):
            name = str(item.get("name", "")).strip()
            shift = str(item.get("shift", "Both")).strip()
            role = str(item.get("role", "site")).strip().lower()
        else:
            name = str(item).strip()
            shift = "Both"
            role = "site"
        if role not in ("site", "quality", "production"):
            role = "site"
        self.edit_supervisor_var.set(name)
        self.edit_supervisor_shift_var.set(shift if shift in ("Morning", "Night", "Both") else "Both")
        self.edit_supervisor_shift_menu.set(self._menu_label_from_shift(self.edit_supervisor_shift_var.get()))
        self.edit_supervisor_role_var.set(role)
        self.edit_supervisor_role_menu.set(self._role_label_from_value(role))

    def _add_supervisor(self):
        name = self._normalize_supervisor_name(self.new_supervisor_var.get())
        shift = self.new_supervisor_shift_var.get()
        role = self.new_supervisor_role_var.get()
        if shift not in ("Morning", "Night", "Both"):
            shift = "Both"
        if role not in ("site", "quality", "production"):
            role = "site"
        if not name:
            return
        if any(name.lower() == str((x.get("name") if isinstance(x, dict) else x)).lower() for x in self.data.get("supervisors", [])):
            popup_ok(self, tr("duplicate", self.lang), tr("already_exists", self.lang, name=name),
                     kind="warning", theme_mode=self.theme_mode)
            return
        self.data["supervisors"].append({"name": name, "shift": shift, "role": role})
        self.data["supervisors"].sort(key=lambda x: str(x.get("name", "")).lower() if isinstance(x, dict) else str(x).lower())
        self._people_modified = True
        self.new_supervisor_var.set("")
        self.new_supervisor_shift_var.set("Both")
        self.new_supervisor_shift_menu.set(self._shift_label_from_value("Both"))
        self.new_supervisor_role_var.set("site")
        self.new_supervisor_role_menu.set(self._role_label_from_value("site"))
        self._refresh_supervisors_list()

    def _edit_supervisor(self):
        if self.selected_supervisor_idx is None:
            return
        old_item = self.data["supervisors"][self.selected_supervisor_idx]
        old_name = str(old_item.get("name", "") if isinstance(old_item, dict) else old_item).strip()
        new_name = self._normalize_supervisor_name(self.edit_supervisor_var.get())
        shift = self.edit_supervisor_shift_var.get()
        role = self.edit_supervisor_role_var.get()
        if shift not in ("Morning", "Night", "Both"):
            shift = "Both"
        if role not in ("site", "quality", "production"):
            role = "site"
        if not new_name:
            return
        if new_name.lower() != old_name.lower() and any(
            new_name.lower() == str((x.get("name") if isinstance(x, dict) else x)).lower()
            for x in self.data.get("supervisors", [])
        ):
            popup_ok(self, tr("duplicate", self.lang), tr("already_exists", self.lang, name=new_name),
                     kind="warning", theme_mode=self.theme_mode)
            return
        self.data["supervisors"][self.selected_supervisor_idx] = {"name": new_name, "shift": shift, "role": role}
        self.data["supervisors"].sort(key=lambda x: str(x.get("name", "")).lower() if isinstance(x, dict) else str(x).lower())
        self._people_modified = True
        self.selected_supervisor_idx = None
        self.edit_supervisor_var.set("")
        self.edit_supervisor_shift_var.set("Both")
        self.edit_supervisor_shift_menu.set(self._shift_label_from_value("Both"))
        self.edit_supervisor_role_var.set("site")
        self.edit_supervisor_role_menu.set(self._role_label_from_value("site"))
        self._refresh_supervisors_list()

    def _delete_supervisor(self):
        if self.selected_supervisor_idx is None:
            return
        del self.data["supervisors"][self.selected_supervisor_idx]
        self._people_modified = True
        self.selected_supervisor_idx = None
        self.edit_supervisor_var.set("")
        self.edit_supervisor_shift_var.set("Both")
        self.edit_supervisor_shift_menu.set(self._shift_label_from_value("Both"))
        self.edit_supervisor_role_var.set("site")
        self.edit_supervisor_role_menu.set(self._role_label_from_value("site"))
        self._refresh_supervisors_list()

    def _refresh_lines_list(self):
        if hasattr(self, "lines_listbox"):
            self.lines_listbox.delete(0, "end")
            for line_name in self.data["lines"]:
                self.lines_listbox.insert("end", line_name)
        if hasattr(self, "ops_listbox"):
            self.ops_listbox.delete(0, "end")
            for op_name in self.data["ops"]:
                self.ops_listbox.insert("end", op_name)

    def _on_line_select(self, _event):
        sel = self.lines_listbox.curselection()
        if not sel:
            return
        self.selected_line_idx = sel[0]
        self.edit_line_var.set(self.data["lines"][self.selected_line_idx])

    def _normalize_line_name(self, value):
        return value.strip()

    def _add_line_header(self):
        name = self._normalize_line_name(self.new_line_var.get())
        if not name or name in self.data["lines"]:
            return
        self.data["lines"].append(name)
        self.new_line_var.set("")
        self._refresh_lines_list()

    def _edit_line_header(self):
        if self.selected_line_idx is None:
            return
        old_name = self.data["lines"][self.selected_line_idx]
        new_name = self._normalize_line_name(self.edit_line_var.get())
        if not new_name:
            return
        if new_name != old_name and new_name in self.data["lines"]:
            return
        self.data["lines"][self.selected_line_idx] = new_name
        self.selected_line_idx = None
        self.edit_line_var.set("")
        self._refresh_lines_list()

    def _delete_line_header(self):
        if self.selected_line_idx is None:
            return
        del self.data["lines"][self.selected_line_idx]
        self.selected_line_idx = None
        self.edit_line_var.set("")
        self._refresh_lines_list()

    def _on_op_select(self, _event):
        sel = self.ops_listbox.curselection()
        if not sel:
            return
        self.selected_op_idx = sel[0]
        self.edit_op_var.set(self.data["ops"][self.selected_op_idx])

    def _normalize_op_name(self, value):
        return value.strip()

    def _add_op_line(self):
        name = self._normalize_op_name(self.new_op_var.get())
        if name.lower() in {s.lower() for s in WORKER_EXTRA_SKILLS}:
            popup_ok(self, tr("reserved", self.lang), tr("reserved_skill_msg", self.lang),
                     kind="warning", theme_mode=self.theme_mode)
            return
        if not name or name in self.data["ops"]:
            return
        self.data["ops"].append(name)
        self.new_op_var.set("")
        self._after_ops_changed()

    def _edit_op_line(self):
        if self.selected_op_idx is None:
            return
        old_name = self.data["ops"][self.selected_op_idx]
        new_name = self._normalize_op_name(self.edit_op_var.get())
        if new_name.lower() in {s.lower() for s in WORKER_EXTRA_SKILLS}:
            popup_ok(self, tr("reserved", self.lang), tr("reserved_skill_msg", self.lang),
                     kind="warning", theme_mode=self.theme_mode)
            return
        if not new_name:
            return
        if new_name != old_name and new_name in self.data["ops"]:
            return
        self.data["ops"][self.selected_op_idx] = new_name
        for worker in self.data["workers"]:
            ops = worker.get("ops", {})
            if old_name in ops:
                lv = ops.pop(old_name)
                ops.setdefault(new_name, lv)
        self.selected_op_idx = None
        self.edit_op_var.set("")
        self._after_ops_changed()

    def _delete_op_line(self):
        if self.selected_op_idx is None:
            return
        op_name = self.data["ops"][self.selected_op_idx]
        del self.data["ops"][self.selected_op_idx]
        for worker in self.data["workers"]:
            worker.get("ops", {}).pop(op_name, None)
        self.selected_op_idx = None
        self.edit_op_var.set("")
        self._after_ops_changed()

    def _after_ops_changed(self):
        self._refresh_lines_list()
        self._rebuild_ops_editor()
        self._refresh_workers_list()
        self._refresh_matrix()

    def _refresh_matrix(self):
        if not hasattr(self, "matrix_table"):
            return
        for child in self.matrix_table.winfo_children():
            child.destroy()
        ops = self.data["ops"]
        workers = self.data["workers"]
        header = [tr("name", self.lang), tr("shift", self.lang)] + ops

        def add_cell(row, col, text, bg, fg, width=12, bold=False):
            font = (self.font_semibold if bold else self.font_text, 10, "bold" if bold else "normal")
            label = tk.Label(
                self.matrix_table,
                text=text,
                bg=bg,
                fg=fg,
                font=font,
                width=width,
                padx=8,
                pady=6,
                anchor="center",
                highlightthickness=1,
                highlightbackground=BORDER,
            )
            label.grid(row=row, column=col, sticky="nsew")

        for col, title in enumerate(header):
            add_cell(0, col, title, BG_APP, TEXT_PRIMARY, width=18 if col == 0 else 10, bold=True)

        if not workers:
            add_cell(1, 0, tr("no_workers", self.lang), BG_PANEL_ALT, TEXT_MUTED, width=24)
            return

        # Shift A (Morning + Both) / Shift B (Night + Both) 두 섹션으로 분리.
        sections = (
            ("Shift A", ("Morning", "Both")),
            ("Shift B", ("Night", "Both")),
        )
        total_cols = len(header)
        next_row = 1
        zebra = 0  # zebra 패턴 섹션 무관하게 유지

        def add_section_header(row, label):
            section = tk.Label(
                self.matrix_table,
                text=label,
                bg=BG_APP,
                fg=ACCENT,
                font=(self.font_semibold, 11, "bold"),
                anchor="w",
                padx=10,
                pady=6,
                highlightthickness=1,
                highlightbackground=BORDER,
            )
            section.grid(row=row, column=0, columnspan=total_cols, sticky="nsew")

        for section_label, allowed_shifts in sections:
            add_section_header(next_row, section_label)
            next_row += 1
            section_workers = [
                w for w in workers if w.get("shift", "Morning") in allowed_shifts
            ]
            if not section_workers:
                add_cell(next_row, 0, tr("no_workers", self.lang), BG_PANEL_ALT, TEXT_MUTED, width=24)
                next_row += 1
                continue
            for worker in section_workers:
                shift_value = worker.get("shift", "Morning")
                shift_short = "A" if shift_value == "Morning" else ("B" if shift_value == "Night" else "A+B")
                row_bg = BG_PANEL if zebra % 2 else BG_PANEL_ALT
                add_cell(next_row, 0, worker.get("name", ""), row_bg, TEXT_PRIMARY, width=18, bold=True)
                add_cell(next_row, 1, shift_short, row_bg, SHIFT_COLOR.get(shift_value, ACCENT), width=8)
                for col_idx, op_name in enumerate(ops, start=2):
                    lv = worker.get("ops", {}).get(op_name)
                    if lv is None:
                        text, fg = "-", TEXT_MUTED
                    else:
                        text, fg = str(lv), LEV_COLORS.get(int(lv), TEXT_PRIMARY)
                    add_cell(next_row, col_idx, text, row_bg, fg, width=10)
                next_row += 1
                zebra += 1
        self.matrix_table.update_idletasks()
        self._sync_matrix_scrollregion()

    def _refresh_matrix(self):
        if not hasattr(self, "matrix_table"):
            return
        for child in self.matrix_table.winfo_children():
            child.destroy()

        ops = self.data["ops"]
        workers = self.data["workers"]
        header = [tr("name", self.lang), tr("shift", self.lang)] + ops
        total_cols = len(header)

        def add_cell(parent, row, col, text, bg, fg, width=12, bold=False, columnspan=1):
            font = (self.font_semibold if bold else self.font_text, 10, "bold" if bold else "normal")
            label = tk.Label(
                parent,
                text=text,
                bg=bg,
                fg=fg,
                font=font,
                width=width,
                padx=8,
                pady=6,
                anchor="center",
                highlightthickness=1,
                highlightbackground=BORDER,
            )
            label.grid(row=row, column=col, columnspan=columnspan, sticky="nsew")

        sections = (
            ("Shift A", ("Morning", "Both")),
            ("Shift B", ("Night", "Both")),
        )
        for section_idx, (section_label, allowed_shifts) in enumerate(sections):
            section_table = tk.Frame(self.matrix_table, bg=BG_PANEL_ALT)
            section_pad = (0, 14) if section_idx == 0 else (14, 0)
            section_table.grid(row=0, column=section_idx, sticky="nsew", padx=section_pad)
            self.matrix_table.grid_columnconfigure(section_idx, weight=1)
            for col in range(total_cols):
                section_table.grid_columnconfigure(col, weight=1)

            add_cell(section_table, 0, 0, section_label, BG_APP, ACCENT, width=24, bold=True, columnspan=total_cols)
            for col, title in enumerate(header):
                add_cell(section_table, 1, col, title, BG_APP, TEXT_PRIMARY, width=18 if col == 0 else 10, bold=True)

            section_workers = [
                w for w in workers if w.get("shift", "Morning") in allowed_shifts
            ]
            if not section_workers:
                add_cell(
                    section_table,
                    2,
                    0,
                    tr("no_workers", self.lang),
                    BG_PANEL_ALT,
                    TEXT_MUTED,
                    width=24,
                    columnspan=total_cols,
                )
                continue

            for row_idx, worker in enumerate(section_workers, start=2):
                shift_value = worker.get("shift", "Morning")
                shift_short = "A" if shift_value == "Morning" else ("B" if shift_value == "Night" else "A+B")
                row_bg = BG_PANEL if row_idx % 2 else BG_PANEL_ALT
                add_cell(section_table, row_idx, 0, worker.get("name", ""), row_bg, TEXT_PRIMARY, width=18, bold=True)
                add_cell(section_table, row_idx, 1, shift_short, row_bg, SHIFT_COLOR.get(shift_value, ACCENT), width=8)
                for col_idx, op_name in enumerate(ops, start=2):
                    lv = worker.get("ops", {}).get(op_name)
                    if lv is None:
                        text, fg = "-", TEXT_MUTED
                    else:
                        text, fg = str(lv), LEV_COLORS.get(int(lv), TEXT_PRIMARY)
                    add_cell(section_table, row_idx, col_idx, text, row_bg, fg, width=10)

        self.matrix_table.update_idletasks()
        self._sync_matrix_scrollregion()

    # ── Matrix History 탭 ─────────────────────────────────────

    def _build_history_tab(self):
        wrap = ctk.CTkFrame(self.tab_history, fg_color=BG_PANEL)
        wrap.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(1, weight=1)

        # 왼쪽: 스냅샷 목록
        left = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8, width=200)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left.grid_rowconfigure(2, weight=1)
        left.grid_columnconfigure(0, weight=1)
        left.grid_propagate(False)

        ctk.CTkLabel(left, text="Snapshots", font=self._ctk_font(14, "bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 6)
        )
        ctk.CTkButton(
            left, text="↻ Refresh", width=120,
            fg_color="transparent", border_width=1, border_color=ACCENT,
            text_color=ACCENT, font=self._ctk_font(11),
            command=self._load_history_list,
        ).grid(row=1, column=0, padx=12, pady=(0, 8), sticky="w")

        box = tk.Frame(left, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        box.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 12))
        box.grid_rowconfigure(0, weight=1)
        box.grid_columnconfigure(0, weight=1)
        self.history_listbox = tk.Listbox(
            box, bg=BG_PANEL_ALT, fg=TEXT_PRIMARY,
            selectbackground=LIST_SELECT, activestyle="none",
            borderwidth=0, highlightthickness=0, font=(self.font_text, 10),
        )
        self.history_listbox.grid(row=0, column=0, sticky="nsew")
        hsb = tk.Scrollbar(box, command=self.history_listbox.yview)
        hsb.grid(row=0, column=1, sticky="ns")
        self.history_listbox.configure(yscrollcommand=hsb.set)
        self.history_listbox.bind("<<ListboxSelect>>", self._on_history_select)
        self._history_snapshot_ids = []

        # 오른쪽: 매트릭스 표시 영역
        right = ctk.CTkFrame(wrap, fg_color=BG_PANEL_ALT, corner_radius=8)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_rowconfigure(1, weight=1)
        right.grid_columnconfigure(0, weight=1)

        self.history_label = ctk.CTkLabel(
            right, text="— Select a snapshot —",
            font=self._ctk_font(13), text_color=TEXT_MUTED
        )
        self.history_label.grid(row=0, column=0, sticky="w", padx=14, pady=(12, 6))

        table_shell = tk.Frame(right, bg=BG_PANEL_ALT, highlightthickness=1, highlightbackground=BORDER)
        table_shell.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))
        table_shell.grid_rowconfigure(0, weight=1)
        table_shell.grid_columnconfigure(0, weight=1)

        self.history_canvas = tk.Canvas(table_shell, bg=BG_PANEL_ALT, highlightthickness=0)
        self.history_table = tk.Frame(self.history_canvas, bg=BG_PANEL_ALT)
        self.history_canvas_window = self.history_canvas.create_window((0, 0), window=self.history_table, anchor="nw")
        hy_scroll = tk.Scrollbar(table_shell, orient="vertical", command=self.history_canvas.yview)
        hx_scroll = tk.Scrollbar(table_shell, orient="horizontal", command=self.history_canvas.xview)
        self.history_canvas.configure(yscrollcommand=hy_scroll.set, xscrollcommand=hx_scroll.set)
        self.history_canvas.grid(row=0, column=0, sticky="nsew")
        hy_scroll.grid(row=0, column=1, sticky="ns")
        hx_scroll.grid(row=1, column=0, sticky="ew")
        self.history_table.bind("<Configure>", self._sync_history_scrollregion)
        self.after(200, self._load_history_list)

    def _sync_history_scrollregion(self, _event=None):
        if hasattr(self, "history_canvas"):
            self.history_canvas.configure(scrollregion=self.history_canvas.bbox("all"))

    def _load_history_list(self):
        if not hasattr(self, "history_listbox"):
            return
        self.history_listbox.delete(0, "end")
        self._history_snapshot_ids = []
        try:
            import api_client
            client = api_client.get_client()
            if client is None:
                return
            snapshots = client.list_matrix_snapshots()
            for snap in snapshots:
                self._history_snapshot_ids.append(snap["id"])
                self.history_listbox.insert("end", snap["snapshot_at"])
        except Exception as e:
            print(f"[API] 히스토리 목록 로드 실패: {e}")

    def _on_history_select(self, _event):
        sel = self.history_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if idx >= len(self._history_snapshot_ids):
            return
        snapshot_id = self._history_snapshot_ids[idx]
        # 이미 표시 중인 스냅샷이면 스킵
        if getattr(self, "_current_history_snapshot_id", None) == snapshot_id:
            return
        try:
            import api_client
            client = api_client.get_client()
            if client is None:
                return
            snap = client.get_matrix_snapshot(snapshot_id)
            if snap is None:
                return
            self._current_history_snapshot_id = snapshot_id
            self.history_label.configure(text=f"Snapshot: {snap['snapshot_at']}")
            self._render_history_matrix(snap["workers"], snap["supervisors"])
        except Exception as e:
            print(f"[API] 히스토리 스냅샷 로드 실패: {e}")

    def _render_history_matrix(self, workers: list, supervisors: list):
        if not hasattr(self, "history_table"):
            return
        for child in self.history_table.winfo_children():
            child.destroy()

        ops = self.data["ops"]
        header = ["Name", "Shift"] + ops
        total_cols = len(header)

        def add_cell(parent, row, col, text, bg, fg, width=12, bold=False, columnspan=1):
            font = (self.font_semibold if bold else self.font_text, 10, "bold" if bold else "normal")
            lbl = tk.Label(
                parent, text=text, bg=bg, fg=fg, font=font,
                width=width, padx=8, pady=6, anchor="center",
                highlightthickness=1, highlightbackground=BORDER,
            )
            lbl.grid(row=row, column=col, columnspan=columnspan, sticky="nsew")

        sections = (
            ("Shift A", ("Morning", "Both")),
            ("Shift B", ("Night", "Both")),
        )
        for sec_idx, (sec_label, allowed_shifts) in enumerate(sections):
            sec_frame = tk.Frame(self.history_table, bg=BG_PANEL_ALT)
            sec_pad = (0, 14) if sec_idx == 0 else (14, 0)
            sec_frame.grid(row=0, column=sec_idx, sticky="nsew", padx=sec_pad)
            self.history_table.grid_columnconfigure(sec_idx, weight=1)
            for col in range(total_cols):
                sec_frame.grid_columnconfigure(col, weight=1)

            add_cell(sec_frame, 0, 0, sec_label, BG_APP, ACCENT, width=24, bold=True, columnspan=total_cols)
            for col, title in enumerate(header):
                add_cell(sec_frame, 1, col, title, BG_APP, TEXT_PRIMARY, width=18 if col == 0 else 10, bold=True)

            sec_workers = [w for w in workers if w.get("shift", "Morning") in allowed_shifts]
            if not sec_workers:
                add_cell(sec_frame, 2, 0, "No workers", BG_PANEL_ALT, TEXT_MUTED, width=24, columnspan=total_cols)
                continue
            for row_idx, worker in enumerate(sec_workers, start=2):
                shift_value = worker.get("shift", "Morning")
                shift_short = "A" if shift_value == "Morning" else ("B" if shift_value == "Night" else "A+B")
                row_bg = BG_PANEL if row_idx % 2 else BG_PANEL_ALT
                add_cell(sec_frame, row_idx, 0, worker.get("name", ""), row_bg, TEXT_PRIMARY, width=18, bold=True)
                add_cell(sec_frame, row_idx, 1, shift_short, row_bg, SHIFT_COLOR.get(shift_value, ACCENT), width=8)
                for col_idx, op_name in enumerate(ops, start=2):
                    lv = worker.get("ops", {}).get(op_name)
                    text_val = "-" if lv is None else str(lv)
                    fg = TEXT_MUTED if lv is None else LEV_COLORS.get(int(lv), TEXT_PRIMARY)
                    add_cell(sec_frame, row_idx, col_idx, text_val, row_bg, fg, width=10)

        self.history_table.update_idletasks()
        self._sync_history_scrollregion()

    def _on_tab_change(self):
        tab = self.tabs.get()
        if tab == tr("workers_tab", self.lang):
            self._refresh_workers_list()
            self._rebuild_ops_editor()
        elif tab == tr("supervisors_tab", self.lang):
            self._refresh_supervisors_list()
        elif tab == tr("lines_tab", self.lang):
            self._refresh_lines_list()
        elif tab == tr("ops_tab", self.lang):
            self._refresh_matrix()
        elif tab == "Matrix History":
            self._load_history_list()

    def _save_close(self):
        current_pin = self.pin_current_var.get().strip()
        new_pin = self.pin_new_var.get().strip()
        if current_pin or new_pin:
            if not current_pin or not new_pin:
                popup_ok(self, tr("validation", self.lang), tr("pin_change_require_both", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            if not verify_admin_pin(self.data, current_pin):
                popup_ok(self, tr("validation", self.lang), tr("current_pin_wrong", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            if not new_pin.isdigit():
                popup_ok(self, tr("validation", self.lang), tr("pin_digits_only", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            if len(new_pin) < 4:
                popup_ok(self, tr("validation", self.lang), tr("pin_short", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            set_admin_pin(self.data, new_pin)

        current_qc_pin = self.qc_pin_current_var.get().strip()
        new_qc_pin = self.qc_pin_new_var.get().strip()
        if current_qc_pin or new_qc_pin:
            if not current_qc_pin or not new_qc_pin:
                popup_ok(self, tr("validation", self.lang), tr("pin_change_require_both", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            if not verify_qc_pin(self.data, current_qc_pin):
                popup_ok(self, tr("validation", self.lang), tr("current_pin_wrong", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            if not new_qc_pin.isdigit():
                popup_ok(self, tr("validation", self.lang), tr("pin_digits_only", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            if len(new_qc_pin) < 4:
                popup_ok(self, tr("validation", self.lang), tr("pin_short", self.lang), kind="warning", theme_mode=self.theme_mode)
                return
            set_qc_pin(self.data, new_qc_pin)

        lang = self.lang_var.get()
        if lang not in ("ko", "en", "es"):
            lang = "ko"
        self.data["language"] = lang
        self.data["workers"].sort(key=lambda w: w.get("name", "").lower())
        self.data["supervisors"].sort(
            key=lambda x: str(x.get("name", "")).lower() if isinstance(x, dict) else str(x).lower()
        )
        try:
            save_data_with_api(self.data, snapshot=self._people_modified)
        except Exception as e:
            popup_ok(self, "Save Failed", f"Failed to save to server.\n\n{e}",
                     kind="error", theme_mode=self.theme_mode)
            return
        popup_ok(self, tr("saved_ok", self.lang), tr("admin_saved", self.lang),
                 kind="info", theme_mode=self.theme_mode)
        self.destroy()
