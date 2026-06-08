import tkinter as tk
from tkinter import font as tkfont

from font_theme import default_semibold_family


def _hex_to_rgb(color):
    color = color.lstrip("#")
    if len(color) != 6:
        return (0, 0, 0)
    return tuple(int(color[i : i + 2], 16) for i in (0, 2, 4))


def _rgb_to_hex(rgb):
    r, g, b = rgb
    return f"#{r:02x}{g:02x}{b:02x}"


def mix_color(color_a, color_b, ratio):
    ratio = max(0.0, min(1.0, ratio))
    a = _hex_to_rgb(color_a)
    b = _hex_to_rgb(color_b)
    mixed = (
        int(a[0] + (b[0] - a[0]) * ratio),
        int(a[1] + (b[1] - a[1]) * ratio),
        int(a[2] + (b[2] - a[2]) * ratio),
    )
    return _rgb_to_hex(mixed)


def rounded_points(x1, y1, x2, y2, radius):
    r = max(0, min(radius, (x2 - x1) // 2, (y2 - y1) // 2))
    # Canonical rounded-rect control points for Tk canvas smoothing.
    return [
        x1 + r,
        y1,
        x1 + r,
        y1,
        x2 - r,
        y1,
        x2 - r,
        y1,
        x2,
        y1,
        x2,
        y1 + r,
        x2,
        y1 + r,
        x2,
        y2 - r,
        x2,
        y2 - r,
        x2,
        y2,
        x2 - r,
        y2,
        x2 - r,
        y2,
        x1 + r,
        y2,
        x1 + r,
        y2,
        x1,
        y2,
        x1,
        y2 - r,
        x1,
        y2 - r,
        x1,
        y1 + r,
        x1,
        y1 + r,
        x1,
        y1,
    ]


class RoundedPanel(tk.Canvas):
    def __init__(
        self,
        master,
        *,
        bg_color,
        border_color=None,
        border_width=1,
        radius=20,
        padding=10,
        width=None,
        height=None,
        canvas_bg=None,
    ):
        super().__init__(
            master,
            highlightthickness=0,
            bd=0,
            bg=canvas_bg or master.cget("bg"),
            width=width,
            height=height,
        )
        self.bg_color = bg_color
        self.border_color = border_color
        self.border_width = border_width
        self.radius = radius
        self.padding = padding
        self.content = tk.Frame(self, bg=self.bg_color, highlightthickness=0, bd=0)
        self.bind("<Configure>", self._redraw)
        self.after(0, self._redraw)

    def set_style(self, *, bg_color=None, border_color=None):
        if bg_color is not None:
            self.bg_color = bg_color
            self.content.configure(bg=self.bg_color)
        if border_color is not None:
            self.border_color = border_color
        self._redraw()

    def _redraw(self, _=None):
        w = max(2, self.winfo_width())
        h = max(2, self.winfo_height())
        self.delete("all")

        if self.border_color and self.border_width > 0:
            pts = rounded_points(0, 0, w, h, self.radius)
            self.create_polygon(pts, smooth=True, splinesteps=64, fill=self.border_color, outline="")
            inset = self.border_width
        else:
            inset = 0

        pts_inner = rounded_points(inset, inset, w - inset, h - inset, self.radius - inset)
        self.create_polygon(pts_inner, smooth=True, splinesteps=64, fill=self.bg_color, outline="")

        inner_pad = inset + self.padding
        cw = max(1, w - (inner_pad * 2))
        ch = max(1, h - (inner_pad * 2))
        self.create_window(
            inner_pad,
            inner_pad,
            anchor="nw",
            window=self.content,
            width=cw,
            height=ch,
        )


class RoundedButton(tk.Canvas):
    def __init__(
        self,
        master,
        *,
        text,
        command,
        bg,
        fg,
        hover_bg=None,
        active_bg=None,
        radius=16,
        font=None,
        padx=16,
        pady=8,
        width=None,
        height=None,
    ):
        if font is None:
            self._font = (default_semibold_family(master), 10)
        else:
            self._font = font
        self._text = text
        self._command = command
        self._base_bg = bg
        self._fg = fg
        self._hover_bg = hover_bg or mix_color(bg, "#ffffff", 0.10)
        self._active_bg = active_bg or mix_color(bg, "#000000", 0.12)
        self._radius = radius
        self._state_bg = self._base_bg

        font_obj = tkfont.Font(master=master, font=self._font)
        calc_w = font_obj.measure(self._text) + (padx * 2)
        calc_h = font_obj.metrics("linespace") + (pady * 2)

        super().__init__(
            master,
            highlightthickness=0,
            bd=0,
            bg=master.cget("bg"),
            width=width or calc_w,
            height=height or calc_h,
            cursor="hand2",
        )
        self.bind("<Configure>", self._redraw)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.after(0, self._redraw)

    def _on_enter(self, _):
        self._state_bg = self._hover_bg
        self._redraw()

    def _on_leave(self, _):
        self._state_bg = self._base_bg
        self._redraw()

    def _on_press(self, _):
        self._state_bg = self._active_bg
        self._redraw()

    def _on_release(self, event):
        inside = 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height()
        self._state_bg = self._hover_bg if inside else self._base_bg
        self._redraw()
        if inside and callable(self._command):
            self._command()

    def set_style(self, *, bg=None, fg=None):
        if bg is not None:
            self._base_bg = bg
            self._hover_bg = mix_color(bg, "#ffffff", 0.10)
            self._active_bg = mix_color(bg, "#000000", 0.12)
            self._state_bg = self._base_bg
        if fg is not None:
            self._fg = fg
        self._redraw()

    def _redraw(self, _=None):
        w = max(2, self.winfo_width())
        h = max(2, self.winfo_height())
        self.delete("all")
        pts = rounded_points(0, 0, w, h, self._radius)
        self.create_polygon(pts, smooth=True, splinesteps=64, fill=self._state_bg, outline="")
        self.create_text(
            w // 2,
            h // 2,
            text=self._text,
            fill=self._fg,
            font=self._font,
        )
