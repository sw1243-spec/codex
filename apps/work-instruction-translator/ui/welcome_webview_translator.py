"""Startup webview launcher for high-fidelity welcome UI."""

from __future__ import annotations

from pathlib import Path
from typing import Callable
from urllib.parse import parse_qs, urlencode

from PySide6.QtCore import QEvent, QEventLoop, QPoint, Qt, QTimer, QUrl
from PySide6.QtGui import QColor, QCursor, QIcon, QPixmap
from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineSettings
from PySide6.QtWebEngineWidgets import QWebEngineView
from PySide6.QtWidgets import QApplication, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

CONTINUE_SCHEME = "wiapp"
CONTINUE_HOST = "continue"
ICON_DIR = Path(__file__).resolve().parents[1] / "assets" / "icons"
TRANSLATOR_ICON_PNG = ICON_DIR / "translator_orb_icon.png"
TRANSLATOR_ICON_ICO = ICON_DIR / "translator_orb_icon.ico"

TITLEBAR_THEME: dict[str, str] = {
    "titlebar_bg": "#0C1730",
    "titlebar_border": "#1C2C49",
    "icon_start": "#0091FF",
    "icon_end": "#6D7CFF",
    "title_color": "#EBF1FF",
    "button_bg": "#0C1730",
    "button_text": "#E6EDFF",
    "button_hover": "#1A2D52",
    "button_close_hover": "#8B2E54",
    "window_bg": "#020711",
}


class WelcomePage(QWebEnginePage):
    """Intercept custom continue link from the web welcome page."""

    def __init__(self, on_continue: Callable[[str | None], None], parent: QWebEngineView):
        super().__init__(parent)
        self._on_continue = on_continue

    def acceptNavigationRequest(self, url: QUrl, navigation_type, is_main_frame: bool) -> bool:
        if url.scheme() == CONTINUE_SCHEME and url.host() == CONTINUE_HOST:
            theme_mode: str | None = None
            query_text = url.query() or ""
            if query_text:
                parsed = parse_qs(query_text)
                theme_value = parsed.get("theme", [None])[0]
                if theme_value in {"dark", "light"}:
                    theme_mode = theme_value
            self._on_continue(theme_mode)
            return False
        return super().acceptNavigationRequest(url, navigation_type, is_main_frame)


class TitleBar(QWidget):
    """Custom title bar for frameless startup window."""

    def __init__(self, host_window: "FramelessWelcomeWindow", theme: dict[str, str]) -> None:
        super().__init__(host_window)
        self._host_window = host_window
        self._theme = theme
        self._dragging = False
        self._drag_offset = QPoint()

        self.setFixedHeight(36)
        self.setStyleSheet(
            f"background-color: {self._theme['titlebar_bg']}; "
            f"border-bottom: 1px solid {self._theme['titlebar_border']};"
        )

        layout = QHBoxLayout(self)
        layout.setContentsMargins(10, 0, 8, 0)
        layout.setSpacing(8)

        icon = QLabel(self)
        icon.setFixedSize(16, 16)
        if TRANSLATOR_ICON_PNG.exists():
            pixmap = QPixmap(str(TRANSLATOR_ICON_PNG))
            if not pixmap.isNull():
                icon.setPixmap(
                    pixmap.scaled(
                        16,
                        16,
                        Qt.AspectRatioMode.KeepAspectRatio,
                        Qt.TransformationMode.SmoothTransformation,
                    )
                )
        if icon.pixmap() is None:
            icon.setStyleSheet(
                "background: qlineargradient("
                "x1:0, y1:0, x2:1, y2:1, "
                f"stop:0 {self._theme['icon_start']}, stop:1 {self._theme['icon_end']}"
                ");"
                "border-radius: 4px;"
            )
        layout.addWidget(icon)

        title = QLabel(self._host_window.title_text, self)
        title.setStyleSheet(
            f"color: {self._theme['title_color']}; "
            "font-size: 13px; font-family: 'Segoe UI'; font-weight: 600;"
        )
        layout.addWidget(title)
        layout.addStretch(1)

        self.min_button = self._build_button("-")
        self.min_button.clicked.connect(self._host_window.showMinimized)
        layout.addWidget(self.min_button)

        self.max_button = self._build_button("[ ]")
        self.max_button.clicked.connect(self._host_window.toggle_max_restore)
        layout.addWidget(self.max_button)

        self.close_button = self._build_button("X", close=True)
        self.close_button.clicked.connect(self._host_window.close)
        layout.addWidget(self.close_button)

    def _build_button(self, text: str, close: bool = False) -> QPushButton:
        button = QPushButton(text, self)
        hover_bg = self._theme["button_close_hover"] if close else self._theme["button_hover"]
        button.setFixedSize(36, 26)
        button.setCursor(Qt.CursorShape.ArrowCursor)
        button.setStyleSheet(
            "QPushButton {"
            f"background-color: {self._theme['button_bg']};"
            f"color: {self._theme['button_text']};"
            "border: none;"
            "font-size: 11px;"
            "font-family: 'Segoe UI';"
            "}"
            "QPushButton:hover {"
            f"background-color: {hover_bg};"
            "}"
        )
        return button

    def update_maximize_text(self, maximized: bool) -> None:
        self.max_button.setText("[]" if maximized else "[ ]")

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._dragging = True
            self._drag_offset = event.globalPosition().toPoint() - self._host_window.frameGeometry().topLeft()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if self._dragging and event.buttons() & Qt.MouseButton.LeftButton:
            if not self._host_window.isMaximized():
                self._host_window.move(event.globalPosition().toPoint() - self._drag_offset)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        self._dragging = False
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._host_window.toggle_max_restore()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)


class FramelessWelcomeWindow(QWidget):
    """Frameless startup window with a custom title bar."""

    def __init__(self, title_text: str = "Work Instruction Translator") -> None:
        super().__init__()
        self.title_text = title_text
        self._theme = TITLEBAR_THEME
        self.surface_bg = self._theme["window_bg"]
        self.setWindowFlags(Qt.WindowType.FramelessWindowHint | Qt.WindowType.Window)
        self.setStyleSheet(f"background-color: {self.surface_bg};")

        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        self.title_bar = TitleBar(self, self._theme)
        root_layout.addWidget(self.title_bar)

        self.content_host = QWidget(self)
        self.content_host.setStyleSheet(f"background-color: {self.surface_bg};")
        self.content_layout = QVBoxLayout(self.content_host)
        self.content_layout.setContentsMargins(0, 0, 0, 0)
        self.content_layout.setSpacing(0)
        root_layout.addWidget(self.content_host, 1)

    def set_content_widget(self, widget: QWidget) -> None:
        self.content_layout.addWidget(widget)

    def toggle_max_restore(self) -> None:
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()
        self.title_bar.update_maximize_text(self.isMaximized())

    def changeEvent(self, event) -> None:
        if event.type() == QEvent.Type.WindowStateChange:
            self.title_bar.update_maximize_text(self.isMaximized())
        super().changeEvent(event)


def show_welcome_webview(
    index_html: Path,
    *,
    window_title: str = "Work Instruction Translator",
    query_params: dict[str, str] | None = None,
    window_icon_path: Path | None = None,
) -> tuple[bool, str]:
    """Open startup web welcome page and return (accepted, selected_theme_mode)."""
    if not index_html.exists():
        raise FileNotFoundError(index_html)

    try:
        import ctypes

        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "portfolio.workinstruction.translator"
        )
    except Exception:
        pass

    if window_icon_path is None:
        if TRANSLATOR_ICON_ICO.exists():
            window_icon_path = TRANSLATOR_ICON_ICO
        elif TRANSLATOR_ICON_PNG.exists():
            window_icon_path = TRANSLATOR_ICON_PNG

    app = QApplication.instance()
    owns_app = app is None
    if app is None:
        app = QApplication([])
        app.setApplicationName(window_title)
    if window_icon_path is not None and window_icon_path.exists():
        app.setWindowIcon(QIcon(str(window_icon_path)))

    accepted = False
    selected_theme_mode = "dark"

    window = FramelessWelcomeWindow(window_title)
    window.setWindowTitle(window_title)
    if window_icon_path is not None and window_icon_path.exists():
        window.setWindowIcon(QIcon(str(window_icon_path)))
    screen = QApplication.screenAt(QCursor.pos()) if app is not None else None
    if screen is None and app is not None:
        screen = app.primaryScreen()
    if screen is not None:
        area = screen.availableGeometry()
        safe_width = max(900, min(1260, area.width() - 56))
        safe_height = max(560, min(840, area.height() - 92))
    else:
        safe_width, safe_height = 1260, 860

    window.resize(safe_width, safe_height)
    window.setMinimumSize(min(900, safe_width), min(600, safe_height))

    web_view = QWebEngineView(window.content_host)
    web_view.setStyleSheet(f"background-color: {window.surface_bg}; border: none;")
    web_view.hide()

    def accept_and_close(theme_mode: str | None) -> None:
        nonlocal accepted
        nonlocal selected_theme_mode
        accepted = True
        if theme_mode in {"dark", "light"}:
            selected_theme_mode = theme_mode
        window.close()

    page = WelcomePage(accept_and_close, web_view)
    page.setBackgroundColor(QColor(window.surface_bg))
    web_view.setPage(page)

    settings = web_view.settings()
    settings.setAttribute(QWebEngineSettings.WebAttribute.WebGLEnabled, True)
    settings.setAttribute(QWebEngineSettings.WebAttribute.Accelerated2dCanvasEnabled, True)
    settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessFileUrls, True)

    window_visible = False

    def show_window_once() -> None:
        nonlocal window_visible
        if window_visible:
            return
        window_visible = True

        current_screen = QApplication.screenAt(QCursor.pos()) if app is not None else None
        if current_screen is None and app is not None:
            current_screen = app.primaryScreen()
        if current_screen is not None:
            area = current_screen.availableGeometry()
            x_pos = area.left() + max(12, (area.width() - window.width()) // 2)
            y_pos = area.top() + max(12, (area.height() - window.height()) // 2)
            window.move(x_pos, y_pos)

        window.show()
        window.raise_()
        window.activateWindow()
        web_view.show()

    web_view.loadFinished.connect(lambda _ok: show_window_once())
    show_fallback_timer = QTimer(window)
    show_fallback_timer.setSingleShot(True)
    show_fallback_timer.timeout.connect(show_window_once)
    show_fallback_timer.start(1800)

    load_url = QUrl.fromLocalFile(str(index_html.resolve()))
    if query_params:
        normalized_query = {
            str(key): str(value)
            for key, value in query_params.items()
            if str(key).strip() and str(value).strip()
        }
        if normalized_query:
            load_url.setQuery(urlencode(normalized_query))

    web_view.load(load_url)
    window.set_content_widget(web_view)

    if owns_app:
        app.exec()
    else:
        loop = QEventLoop()
        window.destroyed.connect(loop.quit)
        loop.exec()

    return accepted, selected_theme_mode
