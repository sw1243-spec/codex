"""앱 통일 팝업 — tk.Toplevel 기반, 시스템 팝업 대체."""

from __future__ import annotations

import tkinter as tk
from typing import Literal

# ── 팔레트 ────────────────────────────────────────────────────

_PALETTE = {
    "dark": {
        "BG":           "#111418",
        "PANEL":        "#171b22",
        "BORDER":       "#323a46",
        "TEXT":         "#f2f4f7",
        "MUTED":        "#a4aebc",
        "BTN_FG":       "#f2f4f7",
        "BTN_HOVER":    "#2a323e",
        "ACCENT_INFO":  "#74b597",
        "ACCENT_ERROR": "#c9777d",
        "ACCENT_WARN":  "#c8a26f",
        "ACCENT_ASK":   "#93a4ba",
    },
    "light": {
        "BG":           "#f6f8fb",
        "PANEL":        "#ffffff",
        "BORDER":       "#cfd6df",
        "TEXT":         "#1d2530",
        "MUTED":        "#616d7d",
        "BTN_FG":       "#1d2530",
        "BTN_HOVER":    "#d7dee7",
        "ACCENT_INFO":  "#3a9273",
        "ACCENT_ERROR": "#b95d67",
        "ACCENT_WARN":  "#b98b53",
        "ACCENT_ASK":   "#6f859f",
    },
}

_KIND_META = {
    "info":    {"key": "ACCENT_INFO",  "icon": "✓"},
    "error":   {"key": "ACCENT_ERROR", "icon": "✕"},
    "warning": {"key": "ACCENT_WARN",  "icon": "⚠"},
    "ask":     {"key": "ACCENT_ASK",   "icon": "?"},
}

_FONT_FAMILY = "Segoe UI"


# ── 내부 팝업 클래스 ──────────────────────────────────────────

class _AppPopup(tk.Toplevel):
    def __init__(
        self,
        parent: tk.Widget,
        title: str,
        message: str,
        kind: str = "info",
        theme_mode: str = "dark",
        buttons: list[tuple[str, bool]] | None = None,
    ):
        super().__init__(parent)
        self.result: bool = False
        theme = _PALETTE.get(theme_mode, _PALETTE["dark"])
        meta  = _KIND_META.get(kind, _KIND_META["info"])
        accent = theme[meta["key"]]
        icon   = meta["icon"]

        # ── 창 설정 ──────────────────────────────────────────
        self.overrideredirect(True)
        self.configure(bg=theme["BORDER"])
        self.resizable(False, False)
        self.grab_set()
        self.lift()
        self.attributes("-topmost", True)

        # ── 외곽 테두리 (BORDER 색 1px) ──────────────────────
        outer = tk.Frame(self, bg=theme["BORDER"], padx=1, pady=1)
        outer.pack(fill="both", expand=True)

        # ── 타이틀 바 ─────────────────────────────────────────
        title_bar = tk.Frame(outer, bg=theme["BG"], height=40)
        title_bar.pack(fill="x", side="top")
        title_bar.pack_propagate(False)

        # 왼쪽 컬러 스트라이프
        stripe = tk.Frame(title_bar, bg=accent, width=4)
        stripe.pack(side="left", fill="y")

        # 아이콘
        tk.Label(
            title_bar, text=icon, bg=theme["BG"], fg=accent,
            font=(_FONT_FAMILY, 13, "bold"), padx=10,
        ).pack(side="left")

        # 제목
        tk.Label(
            title_bar, text=title, bg=theme["BG"], fg=theme["TEXT"],
            font=(_FONT_FAMILY, 11, "bold"), anchor="w",
        ).pack(side="left", fill="x", expand=True)

        # 닫기 버튼
        close_btn = tk.Label(
            title_bar, text="✕", bg=theme["BG"], fg=theme["MUTED"],
            font=(_FONT_FAMILY, 11), padx=12, cursor="hand2",
        )
        close_btn.pack(side="right")
        close_btn.bind("<Button-1>", lambda _: self._close(False))
        close_btn.bind("<Enter>",    lambda _: close_btn.configure(fg=theme["ACCENT_ERROR"] if "ACCENT_ERROR" in theme else accent))
        close_btn.bind("<Leave>",    lambda _: close_btn.configure(fg=theme["MUTED"]))

        # 드래그 이동
        self._drag_x = 0
        self._drag_y = 0
        for widget in (title_bar, stripe):
            widget.bind("<ButtonPress-1>",   self._drag_start)
            widget.bind("<B1-Motion>",       self._drag_move)

        # ── 본문 ──────────────────────────────────────────────
        body = tk.Frame(outer, bg=theme["PANEL"], padx=24, pady=20)
        body.pack(fill="both", expand=True)

        tk.Label(
            body,
            text=message,
            bg=theme["PANEL"], fg=theme["TEXT"],
            font=(_FONT_FAMILY, 10),
            wraplength=340,
            justify="left",
            anchor="w",
        ).pack(anchor="w", pady=(0, 20))

        # ── 버튼 영역 ─────────────────────────────────────────
        btn_row = tk.Frame(body, bg=theme["PANEL"])
        btn_row.pack(anchor="e")

        if buttons is None:
            buttons = [("OK", True)]

        for label, return_val in reversed(buttons):
            is_primary = return_val is True or (len(buttons) == 1)
            btn_bg  = accent if is_primary else theme["PANEL"]
            btn_fg  = "#ffffff" if is_primary else theme["MUTED"]
            btn_relief = "flat"
            rv = return_val  # closure 캡처

            btn = tk.Label(
                btn_row,
                text=label,
                bg=btn_bg, fg=btn_fg,
                font=(_FONT_FAMILY, 10, "bold"),
                padx=20, pady=6,
                cursor="hand2",
                relief=btn_relief,
                highlightthickness=1,
                highlightbackground=accent if is_primary else theme["BORDER"],
            )
            btn.pack(side="right", padx=(8, 0))
            btn.bind("<Button-1>", lambda _, r=rv: self._close(r))
            if is_primary:
                btn.bind("<Enter>", lambda _, b=btn: b.configure(bg=self._darken(accent)))
                btn.bind("<Leave>", lambda _, b=btn: b.configure(bg=accent))
            else:
                btn.bind("<Enter>", lambda _, b=btn: b.configure(bg=theme["BTN_HOVER"]))
                btn.bind("<Leave>", lambda _, b=btn: b.configure(bg=theme["PANEL"]))

        # ── 크기/위치 ─────────────────────────────────────────
        self.update_idletasks()
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        try:
            px = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
            py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        except Exception:
            px, py = 200, 200
        px = max(0, px)
        py = max(0, py)
        self.geometry(f"{w}x{h}+{px}+{py}")

        self.bind("<Return>", lambda _: self._close(True))
        self.bind("<Escape>", lambda _: self._close(False))

    @staticmethod
    def _darken(hex_color: str) -> str:
        """헥스 색 약간 어둡게."""
        try:
            r = int(hex_color[1:3], 16)
            g = int(hex_color[3:5], 16)
            b = int(hex_color[5:7], 16)
            r, g, b = max(0, r - 25), max(0, g - 25), max(0, b - 25)
            return f"#{r:02x}{g:02x}{b:02x}"
        except Exception:
            return hex_color

    def _drag_start(self, event):
        self._drag_x = event.x_root - self.winfo_x()
        self._drag_y = event.y_root - self.winfo_y()

    def _drag_move(self, event):
        self.geometry(f"+{event.x_root - self._drag_x}+{event.y_root - self._drag_y}")

    def _close(self, result):
        self.result = result
        self.grab_release()
        self.destroy()


# ── 공개 API ──────────────────────────────────────────────────

def popup_ok(
    parent: tk.Widget,
    title: str,
    message: str,
    kind: Literal["info", "error", "warning"] = "info",
    theme_mode: str = "dark",
) -> None:
    """OK 버튼 하나짜리 팝업."""
    p = _AppPopup(parent, title, message, kind=kind, theme_mode=theme_mode)
    parent.wait_window(p)


def popup_ask(
    parent: tk.Widget,
    title: str,
    message: str,
    theme_mode: str = "dark",
    yes_text: str = "Yes",
    no_text: str = "No",
) -> bool:
    """Yes / No 팝업. Yes → True, No / 닫기 → False."""
    p = _AppPopup(
        parent, title, message,
        kind="ask", theme_mode=theme_mode,
        buttons=[(no_text, False), (yes_text, True)],
    )
    parent.wait_window(p)
    return bool(p.result)
