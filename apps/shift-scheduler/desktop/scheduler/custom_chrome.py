import tkinter as tk
from pathlib import Path

from font_theme import default_semibold_family


class _CustomChrome:
    # 클래스 레벨 캐시 — 디스크/Tk 호출 폭발 방지.
    _shared_icon_image = None
    _shared_ico_path = None
    _icon_load_failed = False
    _ico_load_failed = False
    _aumid_applied = False
    _shared_title_icon_image = None
    _title_icon_load_failed = False

    def __init__(
        self,
        window,
        title,
        bg_title,
        bg_body,
        fg_title,
        border,
        close_hover,
        enable_minimize=True,
        enable_maximize=False,
        enable_resize=False,
        min_size=(320, 240),
        show_in_taskbar=False,
    ):
        self.window = window
        self.bg_title = bg_title
        self.bg_body = bg_body
        self.fg_title = fg_title
        self.border = border
        self.close_hover = close_hover
        self.enable_minimize = enable_minimize
        self.enable_maximize = enable_maximize
        self.enable_resize = enable_resize
        self.min_w, self.min_h = min_size
        self.show_in_taskbar = show_in_taskbar
        self._taskbar_hint_applied = False
        self._drag_origin = None
        self._resize_origin = None
        self._restore_after_iconify = False
        self._is_maximized = False
        self._normal_geometry = None
        self._window_icon_image = None
        self._title_icon_image = None
        self.use_native_titlebar = False

        if self.use_native_titlebar:
            self.window.overrideredirect(False)
            self.window.title(title)
            self.window.minsize(self.min_w, self.min_h)
            self.window.configure(bg=self.bg_body)
            self._apply_window_icon()

            self.outer = None
            self.inner = None
            self.title_bar = None
            self.title_wrap = None
            self.title_label = None
            self.title_icon_label = None
            self.content = tk.Frame(self.window, bg=self.bg_body, highlightthickness=0, bd=0)
            self.content.pack(fill="both", expand=True)
            return

        self.window.overrideredirect(True)
        self.window.configure(bg=self.border)
        self._apply_window_icon()
        self.window.bind("<Map>", self._on_map, add="+")
        self.window.bind("<Configure>", self._on_configure, add="+")
        self._apply_native_window_hints()

        semibold = default_semibold_family(self.window)
        ctrl_font = ("Segoe UI", 10, "bold")

        self.outer = tk.Frame(self.window, bg=self.border, highlightthickness=0, bd=0)
        self.outer.pack(fill="both", expand=True)

        self.inner = tk.Frame(self.outer, bg=self.bg_body, highlightthickness=0, bd=0)
        self.inner.pack(fill="both", expand=True, padx=1, pady=1)

        self.title_bar = tk.Frame(self.inner, bg=self.bg_title, height=36, highlightthickness=0, bd=0)
        self.title_bar.pack(fill="x", side="top")
        self.title_bar.pack_propagate(False)

        self.title_wrap = tk.Frame(self.title_bar, bg=self.bg_title, highlightthickness=0, bd=0)
        self.title_wrap.pack(side="left", fill="x", expand=True)

        self.title_icon_label = None
        self._title_icon_image = self._load_title_icon_image()
        if self._title_icon_image is not None:
            self.title_icon_label = tk.Label(
                self.title_wrap,
                image=self._title_icon_image,
                bg=self.bg_title,
                bd=0,
                highlightthickness=0,
            )
            self.title_icon_label.pack(side="left", padx=(10, 8), pady=(0, 0))

        self.title_label = tk.Label(
            self.title_wrap,
            text=title,
            font=(semibold, 10),
            bg=self.bg_title,
            fg=self.fg_title,
            anchor="w",
        )
        self.title_label.pack(
            side="left",
            padx=((2 if self.title_icon_label is not None else 12), 8),
            fill="x",
            expand=True,
        )

        btn_wrap = tk.Frame(self.title_bar, bg=self.bg_title)
        btn_wrap.pack(side="right", padx=(0, 8), pady=4)

        def _ctrl_button(text, command):
            btn = tk.Button(
                btn_wrap,
                text=text,
                font=ctrl_font,
                bg=self.bg_title,
                fg=self.fg_title,
                width=3,
                height=1,
                bd=0,
                relief="flat",
                highlightthickness=0,
                activebackground=self.bg_title,
                activeforeground=self.fg_title,
                cursor="hand2",
                takefocus=0,
                padx=0,
                pady=0,
                command=command,
            )
            btn.pack(side="left", padx=(0, 1))
            return btn

        if self.enable_minimize:
            self.min_btn = _ctrl_button("-", self._minimize)
            self._bind_hover(self.min_btn, bg_hover="__AUTO__")

        if self.enable_maximize:
            self.max_btn = _ctrl_button("[]", self._toggle_maximize)
            self._bind_hover(self.max_btn, bg_hover="__AUTO__")

        self.close_btn = _ctrl_button("X", self.window.destroy)
        self._bind_hover(self.close_btn, bg_hover="__CLOSE__", fg_hover="#ffffff")

        self.content = tk.Frame(self.inner, bg=self.bg_body, highlightthickness=0, bd=0)
        self.content.pack(fill="both", expand=True)

        draggable_widgets = [self.title_bar, self.title_wrap, self.title_label]
        if self.title_icon_label is not None:
            draggable_widgets.append(self.title_icon_label)

        for widget in draggable_widgets:
            widget.bind("<ButtonPress-1>", self._drag_start)
            widget.bind("<B1-Motion>", self._drag_move)
            if self.enable_maximize:
                widget.bind("<Double-Button-1>", lambda e: self._toggle_maximize())

        if self.enable_resize:
            self.grip = tk.Frame(self.inner, bg=self.border, width=16, height=16, cursor="size_nw_se")
            self.grip.place(relx=1.0, rely=1.0, anchor="se")
            self.grip.bind("<ButtonPress-1>", self._resize_start)
            self.grip.bind("<B1-Motion>", self._resize_move)

    def _bind_hover(self, widget, bg_hover=None, fg_hover=None):
        widget._base_bg = widget.cget("bg")
        widget._base_fg = widget.cget("fg")

        def on_enter(_):
            hover_bg = bg_hover
            if hover_bg == "__AUTO__":
                base_bg = getattr(widget, "_base_bg", widget.cget("bg"))
                hover_bg = "#d7dce3" if self._is_light_bg(base_bg) else "#262d37"
            elif hover_bg == "__CLOSE__":
                hover_bg = self.close_hover
            if hover_bg is not None:
                widget.config(bg=hover_bg, activebackground=hover_bg)
            if fg_hover is not None:
                widget.config(fg=fg_hover, activeforeground=fg_hover)

        def on_leave(_):
            base_bg = getattr(widget, "_base_bg", widget.cget("bg"))
            base_fg = getattr(widget, "_base_fg", widget.cget("fg"))
            widget.config(bg=base_bg, fg=base_fg, activebackground=base_bg, activeforeground=base_fg)

        widget.bind("<Enter>", on_enter)
        widget.bind("<Leave>", on_leave)

    def _drag_start(self, event):
        if self._is_maximized:
            return
        self._drag_origin = (event.x_root, event.y_root, self.window.winfo_x(), self.window.winfo_y())

    def _drag_move(self, event):
        if self._is_maximized:
            return
        if not self._drag_origin:
            return
        sx, sy, wx, wy = self._drag_origin
        dx = event.x_root - sx
        dy = event.y_root - sy
        self.window.geometry(f"+{wx + dx}+{wy + dy}")

    def _resize_start(self, event):
        if self._is_maximized:
            return
        self._resize_origin = (event.x_root, event.y_root, self.window.winfo_width(), self.window.winfo_height())

    def _resize_move(self, event):
        if self._is_maximized:
            return
        if not self._resize_origin:
            return
        sx, sy, ww, wh = self._resize_origin
        dx = event.x_root - sx
        dy = event.y_root - sy
        nw = max(self.min_w, ww + dx)
        nh = max(self.min_h, wh + dy)
        self.window.geometry(f"{nw}x{nh}")

    def _minimize(self):
        self._restore_after_iconify = True
        self.window.overrideredirect(False)
        self.window.iconify()

    def _toggle_maximize(self):
        if self._is_maximized:
            if self._normal_geometry:
                self.window.geometry(self._normal_geometry)
            self._is_maximized = False
            if self.enable_maximize:
                self.max_btn.config(text="[]")
            return

        self._normal_geometry = self.window.geometry()
        x, y, w, h = self._current_monitor_workarea()
        self.window.geometry(f"{w}x{h}+{x}+{y}")
        self._is_maximized = True
        if self.enable_maximize:
            self.max_btn.config(text="R")

    def _current_monitor_workarea(self):
        try:
            import ctypes

            user32 = ctypes.windll.user32
            self.window.update_idletasks()
            hwnd = int(self.window.winfo_id())
            monitor = user32.MonitorFromWindow(hwnd, 2)
            if monitor:
                class RECT(ctypes.Structure):
                    _fields_ = [
                        ("left", ctypes.c_long),
                        ("top", ctypes.c_long),
                        ("right", ctypes.c_long),
                        ("bottom", ctypes.c_long),
                    ]

                class MONITORINFO(ctypes.Structure):
                    _fields_ = [
                        ("cbSize", ctypes.c_ulong),
                        ("rcMonitor", RECT),
                        ("rcWork", RECT),
                        ("dwFlags", ctypes.c_ulong),
                    ]

                info = MONITORINFO()
                info.cbSize = ctypes.sizeof(MONITORINFO)
                if user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
                    left = int(info.rcWork.left)
                    top = int(info.rcWork.top)
                    right = int(info.rcWork.right)
                    bottom = int(info.rcWork.bottom)
                    width = max(1, right - left)
                    height = max(1, bottom - top)
                    return left, top, width, height
        except Exception:
            pass

        sw = self.window.winfo_screenwidth()
        sh = self.window.winfo_screenheight()
        return 0, 0, sw, sh

    def _on_map(self, _):
        if self._restore_after_iconify and self.window.state() == "normal":
            self.window.after(10, self._restore_override)
        self._apply_window_icon()
        self._apply_native_window_hints()

    def _restore_override(self):
        self.window.overrideredirect(True)
        self._restore_after_iconify = False
        self._apply_window_icon()
        # overrideredirect(True) 가 WS_EX_APPWINDOW 를 날려버리므로
        # 가드 풀고 강제로 재적용해야 taskbar 가 계속 보인다.
        self._taskbar_hint_applied = False
        self._apply_native_window_hints()

    def _on_configure(self, event):
        if event.widget is self.window:
            self._apply_native_window_hints()

    def set_title(self, text):
        if self.use_native_titlebar:
            self.window.title(text)
            return
        self.title_label.config(text=text)

    def set_style(self, *, bg_title=None, bg_body=None, fg_title=None, border=None, close_hover=None):
        if bg_title is not None:
            self.bg_title = bg_title
        if bg_body is not None:
            self.bg_body = bg_body
        if fg_title is not None:
            self.fg_title = fg_title
        if border is not None:
            self.border = border
        if close_hover is not None:
            self.close_hover = close_hover

        if self.use_native_titlebar:
            self.window.configure(bg=self.bg_body)
            self.content.configure(bg=self.bg_body)
            return

        self.window.configure(bg=self.border)
        self.outer.configure(bg=self.border)
        self.inner.configure(bg=self.bg_body)
        self.title_bar.configure(bg=self.bg_title)
        self.title_wrap.configure(bg=self.bg_title)
        self.title_label.configure(bg=self.bg_title, fg=self.fg_title)
        if self.title_icon_label is not None:
            self.title_icon_label.configure(bg=self.bg_title)
        self.content.configure(bg=self.bg_body)

        for btn_name in ("min_btn", "max_btn", "close_btn"):
            if hasattr(self, btn_name):
                btn = getattr(self, btn_name)
                btn.configure(
                    bg=self.bg_title,
                    fg=self.fg_title,
                    activebackground=self.bg_title,
                    activeforeground=self.fg_title,
                )
                btn._base_bg = self.bg_title
                btn._base_fg = self.fg_title

        if hasattr(self, "grip"):
            self.grip.configure(bg=self.border)

    @staticmethod
    def _is_light_bg(color_hex):
        try:
            c = color_hex.lstrip("#")
            if len(c) != 6:
                return False
            r = int(c[0:2], 16)
            g = int(c[2:4], 16)
            b = int(c[4:6], 16)
            luminance = 0.299 * r + 0.587 * g + 0.114 * b
            return luminance >= 168
        except Exception:
            return False

    def _apply_native_window_hints(self):
        # overrideredirect(True) 윈도우는 Windows 기본 동작상 taskbar 에서 사라진다.
        # WS_EX_APPWINDOW 를 강제로 켜서 taskbar 에 노출.
        if not self.show_in_taskbar:
            return
        if self._taskbar_hint_applied:
            return
        import sys as _sys
        if _sys.platform != "win32":
            self._taskbar_hint_applied = True
            return
        try:
            import ctypes
            GWL_EXSTYLE = -20
            WS_EX_APPWINDOW = 0x00040000
            WS_EX_TOOLWINDOW = 0x00000080
            SW_HIDE = 0
            SW_SHOW = 5

            try:
                self.window.update_idletasks()
            except Exception:
                pass

            hwnd = self.window.winfo_id()
            parent = ctypes.windll.user32.GetParent(hwnd)
            if parent:
                hwnd = parent
            if not hwnd:
                # 아직 창 핸들이 준비 안 됨 — 다음 Map 때 다시 시도하도록 플래그 안 켬.
                return

            style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            new_style = (style & ~WS_EX_TOOLWINDOW) | WS_EX_APPWINDOW
            if new_style != style:
                ctypes.windll.user32.SetWindowLongW(hwnd, GWL_EXSTYLE, new_style)
                # taskbar 즉시 갱신: ShowWindow(HIDE) → ShowWindow(SHOW) 를
                # Tk withdraw/deiconify 대신 native API 로 바로 토글.
                # 사용자에게 깜빡임 거의 안 보임.
                ctypes.windll.user32.ShowWindow(hwnd, SW_HIDE)
                ctypes.windll.user32.ShowWindow(hwnd, SW_SHOW)
            self._taskbar_hint_applied = True
        except Exception:
            # 실패면 다음 Map 때 다시 시도하도록 플래그 안 켬.
            pass

    def _icon_base_dir(self):
        return Path(__file__).resolve().parents[1] / "assets" / "icons"

    def _icon_png_path(self):
        return self._icon_base_dir() / "scheduler_orb_icon.png"

    def _icon_ico_path(self):
        return self._icon_base_dir() / "scheduler_orb_icon.ico"

    def _load_title_icon_image(self):
        # 타이틀바용 16px 아이콘도 클래스 레벨에서 1회만 로드.
        if _CustomChrome._shared_title_icon_image is not None:
            return _CustomChrome._shared_title_icon_image
        if _CustomChrome._title_icon_load_failed:
            return None

        icon_png = self._icon_png_path()
        if not icon_png.exists():
            _CustomChrome._title_icon_load_failed = True
            return None

        try:
            image = tk.PhotoImage(file=str(icon_png))
        except Exception:
            _CustomChrome._title_icon_load_failed = True
            return None

        target_px = 16
        if image.width() > target_px or image.height() > target_px:
            sx = max(1, image.width() // target_px)
            sy = max(1, image.height() // target_px)
            image = image.subsample(sx, sy)
        _CustomChrome._shared_title_icon_image = image
        return image

    def _apply_window_icon(self):
        # AUMID는 프로세스 1회만 설정하면 충분하다.
        if not _CustomChrome._aumid_applied:
            try:
                import ctypes

                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                    "portfolio.shiftops.scheduler"
                )
            except Exception:
                pass
            _CustomChrome._aumid_applied = True

        # PNG/ICO 디스크 로드는 클래스 레벨에서 1회만.
        if _CustomChrome._shared_icon_image is None and not _CustomChrome._icon_load_failed:
            icon_png = self._icon_png_path()
            if icon_png.exists():
                try:
                    _CustomChrome._shared_icon_image = tk.PhotoImage(file=str(icon_png))
                except Exception:
                    _CustomChrome._icon_load_failed = True
            else:
                _CustomChrome._icon_load_failed = True

        if _CustomChrome._shared_ico_path is None and not _CustomChrome._ico_load_failed:
            icon_ico = self._icon_ico_path()
            if icon_ico.exists():
                _CustomChrome._shared_ico_path = str(icon_ico)
            else:
                _CustomChrome._ico_load_failed = True

        # iconbitmap default 은 매번 호출해도 가볍지만, 굳이 매 Map 마다 할 필요 없음.
        if not getattr(self, "_icon_applied", False):
            if _CustomChrome._shared_ico_path:
                try:
                    self.window.iconbitmap(default=_CustomChrome._shared_ico_path)
                except Exception:
                    pass

            if _CustomChrome._shared_icon_image is not None:
                try:
                    # default=False (Tk: 두번째 인자가 default 적용 여부 = True 시 모든 새 toplevel 기본값)
                    # True 로 모든 윈도우에 reapply 하면 다른 toplevel 의 Tk 상태를 흔들 수 있음.
                    # 이 윈도우에만 적용.
                    self.window.iconphoto(False, _CustomChrome._shared_icon_image)
                    self._window_icon_image = _CustomChrome._shared_icon_image
                except Exception:
                    pass
            self._icon_applied = True


def apply_custom_chrome(
    window,
    title,
    *,
    bg_title,
    bg_body,
    fg_title,
    border,
    close_hover,
    enable_minimize=True,
    enable_maximize=False,
    enable_resize=False,
    min_size=(320, 240),
    show_in_taskbar=False,
):
    return _CustomChrome(
        window=window,
        title=title,
        bg_title=bg_title,
        bg_body=bg_body,
        fg_title=fg_title,
        border=border,
        close_hover=close_hover,
        enable_minimize=enable_minimize,
        enable_maximize=enable_maximize,
        enable_resize=enable_resize,
        min_size=min_size,
        show_in_taskbar=show_in_taskbar,
    )
