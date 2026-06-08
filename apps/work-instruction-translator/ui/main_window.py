"""ë©”ì¸ ìœˆë„ìš°"""
import customtkinter as ctk
from pathlib import Path
from tkinter import Canvas, PhotoImage, filedialog, messagebox
from typing import Callable
import queue
import threading
from models.file_item import FileItem, TargetLanguage
from utils.file_scanner import FileScanner
from utils.logger import get_logger
from .theme import (
    APP_BG as THEME_APP_BG,
    BROWSE_BUTTON_WIDTH as THEME_BROWSE_BUTTON_WIDTH,
    CAPTION_FONT as THEME_CAPTION_FONT,
    CARD_BG as THEME_CARD_BG,
    CARD_CORNER_RADIUS as THEME_CARD_CORNER_RADIUS,
    CARD_BORDER as THEME_CARD_BORDER,
    FILE_LIST_HEIGHT as THEME_FILE_LIST_HEIGHT,
    HEADER_BG as THEME_HEADER_BG,
    HEADER_FG as THEME_HEADER_FG,
    HEADER_CORNER_RADIUS as THEME_HEADER_CORNER_RADIUS,
    HEADER_PAD_BOTTOM as THEME_HEADER_PAD_BOTTOM,
    HEADER_PAD_TOP as THEME_HEADER_PAD_TOP,
    HEADER_PAD_X as THEME_HEADER_PAD_X,
    HEADER_SUBTITLE_TOP_GAP as THEME_HEADER_SUBTITLE_TOP_GAP,
    HEADER_SUBTITLE_FONT as THEME_HEADER_SUBTITLE_FONT,
    HEADER_SUB_FG as THEME_HEADER_SUB_FG,
    HEADER_TITLE_FONT as THEME_HEADER_TITLE_FONT,
    INPUT_BG as THEME_INPUT_BG,
    INPUT_BORDER as THEME_INPUT_BORDER,
    INPUT_TEXT as THEME_INPUT_TEXT,
    INNER_PAD_X as THEME_INNER_PAD_X,
    INNER_PAD_Y as THEME_INNER_PAD_Y,
    FORM_LABEL_WIDTH as THEME_FORM_LABEL_WIDTH,
    KEY_ENTRY_WIDTH as THEME_KEY_ENTRY_WIDTH,
    LEFT_PANEL_WIDTH as THEME_LEFT_PANEL_WIDTH,
    LOG_HEIGHT as THEME_LOG_HEIGHT,
    OUTER_PAD as THEME_OUTER_PAD,
    PATH_ENTRY_WIDTH as THEME_PATH_ENTRY_WIDTH,
    PROVIDER_MENU_WIDTH as THEME_PROVIDER_MENU_WIDTH,
    PROGRESS_BAR_WIDTH as THEME_PROGRESS_BAR_WIDTH,
    PROGRESS_COLOR as THEME_PROGRESS_COLOR,
    PROGRESS_TRACK as THEME_PROGRESS_TRACK,
    SECTION_PAD_Y as THEME_SECTION_PAD_Y,
    SECTION_TITLE_FONT as THEME_SECTION_TITLE_FONT,
    START_BUTTON_COLOR as THEME_START_BUTTON_COLOR,
    START_BUTTON_HOVER as THEME_START_BUTTON_HOVER,
    START_BUTTON_WIDTH as THEME_START_BUTTON_WIDTH,
    STOP_BUTTON_COLOR as THEME_STOP_BUTTON_COLOR,
    STOP_BUTTON_HOVER as THEME_STOP_BUTTON_HOVER,
    STOP_BUTTON_TEXT as THEME_STOP_BUTTON_TEXT,
    STOP_BUTTON_WIDTH as THEME_STOP_BUTTON_WIDTH,
    CONTROL_BG as THEME_CONTROL_BG,
    CONTROL_HOVER as THEME_CONTROL_HOVER,
    CONTROL_TEXT as THEME_CONTROL_TEXT,
    TEXT_PRIMARY as THEME_TEXT_PRIMARY,
    TEXT_SECONDARY as THEME_TEXT_SECONDARY,
    CHECKBOX_BORDER as THEME_CHECKBOX_BORDER,
    UI_LANGUAGE_MENU_WIDTH as THEME_UI_LANGUAGE_MENU_WIDTH,
    UI_POLL_MS as THEME_UI_POLL_MS,
    WINDOW_SIZE as THEME_WINDOW_SIZE,
)

logger = get_logger(__name__)


class MainWindow(ctk.CTk):
    """WorkInstruction Translator ë©”ì¸ ìœˆë„ìš°"""

    WINDOW_SIZE = THEME_WINDOW_SIZE
    OUTER_PAD = THEME_OUTER_PAD
    SECTION_PAD_Y = THEME_SECTION_PAD_Y
    INNER_PAD_X = THEME_INNER_PAD_X
    INNER_PAD_Y = THEME_INNER_PAD_Y
    PATH_ENTRY_WIDTH = THEME_PATH_ENTRY_WIDTH
    KEY_ENTRY_WIDTH = THEME_KEY_ENTRY_WIDTH
    FORM_LABEL_WIDTH = THEME_FORM_LABEL_WIDTH
    BROWSE_BUTTON_WIDTH = THEME_BROWSE_BUTTON_WIDTH
    START_BUTTON_WIDTH = THEME_START_BUTTON_WIDTH
    STOP_BUTTON_WIDTH = THEME_STOP_BUTTON_WIDTH
    LEFT_PANEL_WIDTH = THEME_LEFT_PANEL_WIDTH
    PROGRESS_BAR_WIDTH = THEME_PROGRESS_BAR_WIDTH
    FILE_LIST_HEIGHT = THEME_FILE_LIST_HEIGHT
    LOG_HEIGHT = THEME_LOG_HEIGHT
    UI_LANGUAGE_MENU_WIDTH = THEME_UI_LANGUAGE_MENU_WIDTH
    PROVIDER_MENU_WIDTH = THEME_PROVIDER_MENU_WIDTH
    CARD_CORNER_RADIUS = THEME_CARD_CORNER_RADIUS
    HEADER_CORNER_RADIUS = THEME_HEADER_CORNER_RADIUS
    HEADER_PAD_X = THEME_HEADER_PAD_X
    HEADER_PAD_TOP = THEME_HEADER_PAD_TOP
    HEADER_PAD_BOTTOM = THEME_HEADER_PAD_BOTTOM
    HEADER_SUBTITLE_TOP_GAP = THEME_HEADER_SUBTITLE_TOP_GAP
    UI_POLL_MS = THEME_UI_POLL_MS
    SECTION_TITLE_FONT = THEME_SECTION_TITLE_FONT
    CAPTION_FONT = THEME_CAPTION_FONT
    HEADER_TITLE_FONT = THEME_HEADER_TITLE_FONT
    HEADER_SUBTITLE_FONT = THEME_HEADER_SUBTITLE_FONT

    APP_BG = THEME_APP_BG
    CARD_BG = THEME_CARD_BG
    CARD_BORDER = THEME_CARD_BORDER
    HEADER_BG = THEME_HEADER_BG
    HEADER_FG = THEME_HEADER_FG
    HEADER_SUB_FG = THEME_HEADER_SUB_FG
    TEXT_PRIMARY = THEME_TEXT_PRIMARY
    TEXT_SECONDARY = THEME_TEXT_SECONDARY
    INPUT_BG = THEME_INPUT_BG
    INPUT_BORDER = THEME_INPUT_BORDER
    INPUT_TEXT = THEME_INPUT_TEXT
    CONTROL_BG = THEME_CONTROL_BG
    CONTROL_HOVER = THEME_CONTROL_HOVER
    CONTROL_TEXT = THEME_CONTROL_TEXT
    PROGRESS_TRACK = THEME_PROGRESS_TRACK
    PROGRESS_COLOR = THEME_PROGRESS_COLOR
    CHECKBOX_BORDER = THEME_CHECKBOX_BORDER
    START_BUTTON_COLOR = THEME_START_BUTTON_COLOR
    START_BUTTON_HOVER = THEME_START_BUTTON_HOVER
    STOP_BUTTON_COLOR = THEME_STOP_BUTTON_COLOR
    STOP_BUTTON_HOVER = THEME_STOP_BUTTON_HOVER
    STOP_BUTTON_TEXT = THEME_STOP_BUTTON_TEXT

    TEXTS = {
        "en": {
            "title": "WorkInstruction Translator",
            "subtitle": "Multi-API document translation for work instructions",
            "welcome_badge": "Apple Design System",
            "welcome_title": "Welcome",
            "welcome_intro": (
                "Start translation from a clean pre-entry screen. "
                "Continue when you are ready to open the main workspace."
            ),
            "welcome_language": "Screen Language:",
            "welcome_feature_1_title": "Hybrid Translation",
            "welcome_feature_1_desc": (
                "DeepL draft plus GPT-4o mini review for natural "
                "and accurate technical output."
            ),
            "welcome_feature_2_title": "Session-only API Keys",
            "welcome_feature_2_desc": (
                "API keys are entered per run and cleared from memory "
                "after translation finishes."
            ),
            "welcome_feature_3_title": "Target Languages",
            "welcome_feature_3_desc": (
                "English source can be translated to Bengali, Spanish, "
                "Wolof, French, and Korean."
            ),
            "welcome_attribution_title": "Attribution",
            "welcome_attribution_line_1": (
                "This entry screen includes design inspiration from shadcn/ui "
                "(MIT License)."
            ),
            "welcome_attribution_line_2": (
                "Reference imagery guidance follows Unsplash license examples."
            ),
            "welcome_continue": "Continue",
            "input_folder": "Input Folder:",
            "output_folder": "Output Folder:",
            "browse": "Browse",
            "theme_mode": "Theme:",
            "ui_language": "App Language:",
            "provider": "Translation API:",
            "claude_review": "Use Claude terminology review",
            "target_languages": "Target Languages:",
            "bengali": "Bengali",
            "spanish": "Spanish",
            "wolof": "Wolof",
            "french": "French",
            "korean": "Korean",
            "google_api": "Google API Key:",
            "deepl_api": "DeepL API Key:",
            "openai_api": "OpenAI API Key:",
            "claude_api": "Claude API Key:",
            "file_list": "Files",
            "logs": "Log",
            "unsupported_header": "Unsupported files (skipped):",
            "waiting": "Waiting...",
            "start": "Start Translation",
            "stop": "Stop",
            "warning_title": "Warning",
            "select_input_warning": "Please select an input folder.",
            "select_output_warning": "Please select an output folder.",
            "input_dialog_title": "Select Input Folder",
            "output_dialog_title": "Select Output Folder",
        },
        "es": {
            "title": "Traductor de Instrucciones de Trabajo",
            "subtitle": "Traduccion documental multi-API para instrucciones de trabajo",
            "welcome_badge": "Sistema de Diseno Apple",
            "welcome_title": "Bienvenido",
            "welcome_intro": (
                "Inicia desde una pantalla limpia antes de entrar al traductor. "
                "Pulsa continuar para abrir el area principal."
            ),
            "welcome_language": "Idioma de pantalla:",
            "welcome_feature_1_title": "Traduccion Hibrida",
            "welcome_feature_1_desc": (
                "Borrador con DeepL y revision con GPT-4o mini para un "
                "resultado tecnico mas natural."
            ),
            "welcome_feature_2_title": "API Keys por sesion",
            "welcome_feature_2_desc": (
                "Las API keys se escriben en cada uso y se borran de memoria "
                "al finalizar."
            ),
            "welcome_feature_3_title": "Idiomas destino",
            "welcome_feature_3_desc": (
                "Desde ingles a Bengali, Espanol, Wolof, Frances y Coreano."
            ),
            "welcome_attribution_title": "Atribucion",
            "welcome_attribution_line_1": (
                "La pantalla inicial toma inspiracion de componentes de shadcn/ui "
                "bajo licencia MIT."
            ),
            "welcome_attribution_line_2": (
                "Las referencias visuales siguen ejemplos de licencia de Unsplash."
            ),
            "welcome_continue": "Continuar",
            "input_folder": "Carpeta de entrada:",
            "output_folder": "Carpeta de salida:",
            "browse": "Buscar",
            "theme_mode": "Tema:",
            "ui_language": "Idioma de la app:",
            "provider": "API de traduccion:",
            "claude_review": "Usar revision terminologica de Claude",
            "target_languages": "Idiomas destino:",
            "bengali": "Bengali",
            "spanish": "Espanol",
            "wolof": "Wolof",
            "french": "Frances",
            "korean": "Coreano",
            "google_api": "Google API Key:",
            "deepl_api": "DeepL API Key:",
            "openai_api": "OpenAI API Key:",
            "claude_api": "Claude API Key:",
            "file_list": "Archivos",
            "logs": "Registro",
            "unsupported_header": "Archivos no compatibles (omitidos):",
            "waiting": "En espera...",
            "start": "Iniciar traduccion",
            "stop": "Detener",
            "warning_title": "Aviso",
            "select_input_warning": "Selecciona una carpeta de entrada.",
            "select_output_warning": "Selecciona una carpeta de salida.",
            "input_dialog_title": "Seleccionar carpeta de entrada",
            "output_dialog_title": "Seleccionar carpeta de salida",
        },
    }

    UI_LANGUAGE_MAP = {
        "English": "en",
        "Espanol": "es",
    }

    THEME_MODE_MAP = {
        "Dark": "dark",
        "Light": "light",
    }

    PROVIDER_DISPLAY_TO_ID = {
        "Hybrid (DeepL -> GPT-4o mini)": "hybrid",
        "DeepL": "deepl",
        "Google Cloud": "google",
        "OpenAI GPT-4o": "openai",
    }
    TRANSLATOR_APP_ID = "portfolio.workinstruction.translator"

    def __init__(self, show_start_overlay: bool = True, initial_theme_mode: str = "dark"):
        """ì´ˆê¸°í™”"""
        self.theme_mode = "light" if initial_theme_mode == "light" else "dark"
        ctk.set_appearance_mode("Light" if self.theme_mode == "light" else "Dark")
        super().__init__()
        self._window_icon_image: PhotoImage | None = None
        self._apply_window_icon()
        self.geometry(self.WINDOW_SIZE)
        try:
            width_str, height_str = self.WINDOW_SIZE.lower().split("x", 1)
            self.minsize(int(width_str), int(height_str))
        except (ValueError, TypeError):
            pass
        self.configure(fg_color=self.APP_BG)

        # ì½œë°± í•¨ìˆ˜
        self.on_translate_start: Callable[[], None] | None = None
        self.on_translate_stop: Callable[[], None] | None = None

        # ìƒíƒœ
        self.files: list[FileItem] = []
        self.ui_language_code = "en"
        self.translation_provider_id = "hybrid"
        self._ui_thread_id = threading.get_ident()
        self._ui_queue: queue.Queue = queue.Queue()
        self.welcome_overlay: ctk.CTkFrame | None = None

        # UI êµ¬ì„±
        self._build_ui()
        if show_start_overlay:
            self._build_welcome_overlay()
        self._apply_language()
        self._apply_visual_theme()
        self.after(self.UI_POLL_MS, self._process_ui_queue)

    @staticmethod
    def _icon_base_dir() -> Path:
        return Path(__file__).resolve().parents[1] / "assets" / "icons"

    @classmethod
    def _icon_png_path(cls) -> Path:
        return cls._icon_base_dir() / "translator_orb_icon.png"

    @classmethod
    def _icon_ico_path(cls) -> Path:
        return cls._icon_base_dir() / "translator_orb_icon.ico"

    def _apply_window_icon(self) -> None:
        try:
            import ctypes

            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(self.TRANSLATOR_APP_ID)
        except Exception:
            pass

        icon_ico = self._icon_ico_path()
        icon_png = self._icon_png_path()

        try:
            if icon_ico.exists():
                self.iconbitmap(default=str(icon_ico))
        except Exception:
            pass

        try:
            if icon_png.exists():
                self._window_icon_image = PhotoImage(file=str(icon_png))
                self.iconphoto(True, self._window_icon_image)
        except Exception:
            pass

    def _t(self, key: str) -> str:
        """í˜„ìž¬ UI ì–¸ì–´ì˜ í…ìŠ¤íŠ¸ ë°˜í™˜"""
        return self.TEXTS.get(self.ui_language_code, self.TEXTS["en"]).get(key, key)

    def _theme_mode_display(self) -> str:
        """Return the display label for the current theme mode."""
        return "Light" if self.theme_mode == "light" else "Dark"

    def _on_theme_mode_change(self, selected: str) -> None:
        """Apply light/dark mode from the theme selector."""
        self.theme_mode = self.THEME_MODE_MAP.get(selected, "dark")
        ctk.set_appearance_mode("Light" if self.theme_mode == "light" else "Dark")
        self._apply_visual_theme()

    def _apply_visual_theme(self) -> None:
        """Refresh style-critical widget colors after theme changes."""
        self.configure(fg_color=self.APP_BG)
        if hasattr(self, "theme_mode_var"):
            self.theme_mode_var.set(self._theme_mode_display())
        for label in (
            "header_title_label",
            "input_folder_label",
            "output_folder_label",
            "theme_mode_label",
            "ui_language_label",
            "provider_label",
            "target_languages_label",
            "google_key_label",
            "deepl_key_label",
            "openai_key_label",
            "claude_key_label",
            "file_list_label",
            "log_label",
        ):
            widget = getattr(self, label, None)
            if widget is not None:
                widget.configure(text_color=self.TEXT_PRIMARY)
        if hasattr(self, "header_subtitle_label"):
            self.header_subtitle_label.configure(text_color=self.TEXT_SECONDARY)
        if hasattr(self, "progress_label"):
            self.progress_label.configure(text_color=self.TEXT_SECONDARY)

    def _build_ui(self) -> None:
        """UI êµ¬ì„±"""
        main_frame = ctk.CTkFrame(self, fg_color="transparent")
        main_frame.pack(fill="both", expand=True, padx=self.OUTER_PAD, pady=self.OUTER_PAD)

        self._build_header_section(main_frame)

        content_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        content_frame.pack(fill="both", expand=True, pady=(self.SECTION_PAD_Y, 0))

        left_panel = ctk.CTkFrame(
            content_frame,
            fg_color="transparent",
            width=self.LEFT_PANEL_WIDTH
        )
        left_panel.pack(side="left", fill="y", padx=(0, self.OUTER_PAD))
        left_panel.pack_propagate(False)

        right_panel = ctk.CTkFrame(content_frame, fg_color="transparent")
        right_panel.pack(side="left", fill="both", expand=True)

        self._build_folder_section(left_panel)
        self._build_config_section(left_panel)
        self._build_progress_section(left_panel)
        self._build_button_section(left_panel)

        self._build_file_list_section(right_panel)
        self._build_log_section(right_panel)

    def _build_welcome_overlay(self) -> None:
        """Build startup welcome overlay shown before entering the workspace."""
        self.welcome_overlay = ctk.CTkFrame(
            self,
            fg_color=("#030305", "#030305"),
            corner_radius=0,
        )
        self.welcome_overlay.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.welcome_overlay.lift()

        shell = ctk.CTkFrame(
            self.welcome_overlay,
            fg_color=("#07070b", "#07070b"),
            border_width=1,
            border_color=("#1d1f26", "#1d1f26"),
            corner_radius=self.CARD_CORNER_RADIUS + 2,
        )
        shell.pack(fill="both", expand=True, padx=24, pady=24)
        shell.bind("<Configure>", self._on_welcome_shell_resize)

        header = ctk.CTkFrame(
            shell,
            fg_color=("#0f1118", "#0f1118"),
            corner_radius=self.HEADER_CORNER_RADIUS,
            border_width=0,
        )
        header.pack(fill="x", padx=self.OUTER_PAD, pady=(self.OUTER_PAD, self.SECTION_PAD_Y))

        self.welcome_badge_label = ctk.CTkLabel(
            header,
            text="",
            font=self.CAPTION_FONT,
            text_color=("#8ea0d1", "#8ea0d1"),
        )
        self.welcome_badge_label.pack(
            anchor="w",
            padx=self.HEADER_PAD_X,
            pady=(self.HEADER_PAD_TOP, 2),
        )

        self.welcome_title_label = ctk.CTkLabel(
            header,
            text="",
            font=self.HEADER_TITLE_FONT,
            text_color=("#f2f5ff", "#f2f5ff"),
        )
        self.welcome_title_label.pack(anchor="w", padx=self.HEADER_PAD_X, pady=(0, 2))

        self.welcome_intro_label = ctk.CTkLabel(
            header,
            text="",
            font=self.HEADER_SUBTITLE_FONT,
            text_color=("#b7bfd6", "#b7bfd6"),
            justify="left",
            anchor="w",
            wraplength=900,
        )
        self.welcome_intro_label.pack(
            anchor="w",
            padx=self.HEADER_PAD_X,
            pady=(0, self.HEADER_PAD_BOTTOM),
        )

        orb_holder = ctk.CTkFrame(shell, fg_color="transparent")
        orb_holder.pack(pady=(2, self.SECTION_PAD_Y))

        self.welcome_orb_canvas = Canvas(
            orb_holder,
            width=330,
            height=330,
            bg="#07070b",
            highlightthickness=0,
            bd=0,
        )
        self.welcome_orb_canvas.pack()
        self._draw_welcome_orb()

        language_row = ctk.CTkFrame(shell, fg_color="transparent")
        language_row.pack(fill="x", padx=self.OUTER_PAD, pady=(0, self.SECTION_PAD_Y))

        self.welcome_language_label = ctk.CTkLabel(
            language_row,
            text="",
            width=140,
            anchor="w",
            text_color=("#d9def0", "#d9def0"),
        )
        self.welcome_language_label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))

        self.welcome_language_menu = ctk.CTkOptionMenu(
            language_row,
            variable=self.ui_language_var,
            values=list(self.UI_LANGUAGE_MAP.keys()),
            command=self._on_ui_language_change,
            width=self.UI_LANGUAGE_MENU_WIDTH,
        )
        self.welcome_language_menu.pack(side="left", padx=(0, self.INNER_PAD_X))

        features_row = ctk.CTkFrame(shell, fg_color="transparent")
        features_row.pack(fill="x", padx=self.OUTER_PAD, pady=(0, self.SECTION_PAD_Y))
        features_row.grid_columnconfigure(0, weight=1)
        features_row.grid_columnconfigure(1, weight=1)
        features_row.grid_columnconfigure(2, weight=1)

        self.welcome_feature_desc_labels: list[ctk.CTkLabel] = []

        def build_feature_card(
            column: int,
            title_label_attr: str,
            desc_label_attr: str,
        ) -> None:
            card = ctk.CTkFrame(
                features_row,
                fg_color=("#0e1016", "#0e1016"),
                border_width=1,
                border_color=("#222634", "#222634"),
                corner_radius=self.CARD_CORNER_RADIUS,
            )
            card.grid(row=0, column=column, sticky="nsew", padx=8)

            title_label = ctk.CTkLabel(
                card,
                text="",
                font=self.SECTION_TITLE_FONT,
                anchor="w",
                justify="left",
                text_color=("#e8ecfb", "#e8ecfb"),
            )
            title_label.pack(
                anchor="w",
                padx=self.INNER_PAD_X,
                pady=(self.INNER_PAD_Y, self.INNER_PAD_Y // 2),
            )
            setattr(self, title_label_attr, title_label)

            desc_label = ctk.CTkLabel(
                card,
                text="",
                font=self.CAPTION_FONT,
                anchor="w",
                justify="left",
                wraplength=260,
                text_color=("#aeb7d1", "#aeb7d1"),
            )
            desc_label.pack(
                anchor="w",
                padx=self.INNER_PAD_X,
                pady=(0, self.INNER_PAD_Y),
            )
            setattr(self, desc_label_attr, desc_label)
            self.welcome_feature_desc_labels.append(desc_label)

        build_feature_card(
            column=0,
            title_label_attr="welcome_feature_1_title_label",
            desc_label_attr="welcome_feature_1_desc_label",
        )
        build_feature_card(
            column=1,
            title_label_attr="welcome_feature_2_title_label",
            desc_label_attr="welcome_feature_2_desc_label",
        )
        build_feature_card(
            column=2,
            title_label_attr="welcome_feature_3_title_label",
            desc_label_attr="welcome_feature_3_desc_label",
        )

        attribution_frame = ctk.CTkFrame(
            shell,
            fg_color=("#0e1016", "#0e1016"),
            border_width=1,
            border_color=("#222634", "#222634"),
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        attribution_frame.pack(fill="x", padx=self.OUTER_PAD, pady=(0, self.SECTION_PAD_Y))

        self.welcome_attribution_title_label = ctk.CTkLabel(
            attribution_frame,
            text="",
            font=self.SECTION_TITLE_FONT,
            anchor="w",
            justify="left",
            text_color=("#e8ecfb", "#e8ecfb"),
        )
        self.welcome_attribution_title_label.pack(
            anchor="w",
            padx=self.INNER_PAD_X,
            pady=(self.INNER_PAD_Y, self.INNER_PAD_Y // 2),
        )

        self.welcome_attribution_line_1_label = ctk.CTkLabel(
            attribution_frame,
            text="",
            font=self.CAPTION_FONT,
            anchor="w",
            justify="left",
            wraplength=900,
            text_color=("#aeb7d1", "#aeb7d1"),
        )
        self.welcome_attribution_line_1_label.pack(anchor="w", padx=self.INNER_PAD_X, pady=(0, 4))

        self.welcome_attribution_line_2_label = ctk.CTkLabel(
            attribution_frame,
            text="",
            font=self.CAPTION_FONT,
            anchor="w",
            justify="left",
            wraplength=900,
            text_color=("#aeb7d1", "#aeb7d1"),
        )
        self.welcome_attribution_line_2_label.pack(
            anchor="w",
            padx=self.INNER_PAD_X,
            pady=(0, self.INNER_PAD_Y),
        )

        footer = ctk.CTkFrame(shell, fg_color="transparent")
        footer.pack(fill="x", padx=self.OUTER_PAD, pady=(0, self.OUTER_PAD))

        self.welcome_continue_button = ctk.CTkButton(
            footer,
            text="",
            width=self.START_BUTTON_WIDTH,
            fg_color=("#2a63ff", "#2a63ff"),
            hover_color=("#3a73ff", "#3a73ff"),
            command=self._dismiss_welcome_overlay,
        )
        self.welcome_continue_button.pack(side="right", padx=self.INNER_PAD_X)

    def _draw_welcome_orb(self) -> None:
        """Render a static shader-like orb inspired by the Figma preview."""
        if not hasattr(self, "welcome_orb_canvas"):
            return
        canvas = self.welcome_orb_canvas
        canvas.delete("all")

        cx = 165
        cy = 165
        # Outer rings
        canvas.create_oval(cx - 158, cy - 158, cx + 158, cy + 158, outline="#273046", width=1)
        canvas.create_oval(cx - 138, cy - 138, cx + 138, cy + 138, outline="#334160", width=1)

        layers = [
            (132, "#111a2e"),
            (118, "#16264a"),
            (102, "#1c3172"),
            (84, "#24459f"),
            (66, "#2f59ce"),
            (48, "#4f7ff0"),
            (32, "#8db1ff"),
            (18, "#d6e5ff"),
        ]
        for radius, color in layers:
            canvas.create_oval(
                cx - radius,
                cy - radius,
                cx + radius,
                cy + radius,
                fill=color,
                outline="",
            )

        # Soft top highlight
        canvas.create_oval(cx - 72, cy - 98, cx + 72, cy - 16, fill="#bcd2ff", outline="")

    def _on_welcome_shell_resize(self, event) -> None:
        """Prevent clipping on startup overlay when window size changes."""
        if not hasattr(self, "welcome_intro_label"):
            return
        shell_width = max(event.width, 640)
        body_wrap = max(420, shell_width - 140)
        card_wrap = max(180, (shell_width - 120) // 3)
        self.welcome_intro_label.configure(wraplength=body_wrap)
        self.welcome_attribution_line_1_label.configure(wraplength=body_wrap)
        self.welcome_attribution_line_2_label.configure(wraplength=body_wrap)
        for label in getattr(self, "welcome_feature_desc_labels", []):
            label.configure(wraplength=card_wrap)

    def _dismiss_welcome_overlay(self) -> None:
        """Hide startup overlay and show the main translator workspace."""
        if not self.welcome_overlay:
            return
        self.welcome_overlay.place_forget()
        self.welcome_overlay.destroy()
        self.welcome_overlay = None
        self.input_folder_entry.focus_set()

    def _build_header_section(self, parent: ctk.CTkFrame) -> None:
        """ìƒë‹¨ í—¤ë”"""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.HEADER_BG,
            corner_radius=self.HEADER_CORNER_RADIUS,
            border_width=1,
            border_color=self.CARD_BORDER,
        )
        frame.pack(fill="x")
        self.header_frame = frame

        self.header_title_label = ctk.CTkLabel(
            frame,
            text="",
            font=self.HEADER_TITLE_FONT,
            text_color=self.HEADER_FG,
        )
        self.header_title_label.pack(
            anchor="w",
            padx=self.HEADER_PAD_X,
            pady=(self.HEADER_PAD_TOP, self.HEADER_SUBTITLE_TOP_GAP),
        )

        self.header_subtitle_label = ctk.CTkLabel(
            frame,
            text="",
            font=self.HEADER_SUBTITLE_FONT,
            text_color=self.HEADER_SUB_FG,
        )
        self.header_subtitle_label.pack(
            anchor="w",
            padx=self.HEADER_PAD_X,
            pady=(0, self.HEADER_PAD_BOTTOM),
        )

    def _build_folder_section(self, parent: ctk.CTkFrame) -> None:
        """Build input/output folder controls."""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            border_width=1,
            border_color=self.CARD_BORDER,
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        frame.pack(fill="x", pady=self.SECTION_PAD_Y)
        self.folder_frame = frame

        input_row = ctk.CTkFrame(frame, fg_color="transparent")
        input_row.pack(
            fill="x",
            padx=self.INNER_PAD_X,
            pady=(self.INNER_PAD_Y, self.INNER_PAD_Y // 2),
        )

        self.input_folder_label = ctk.CTkLabel(
            input_row,
            text="",
            width=self.FORM_LABEL_WIDTH,
            anchor="w",
            text_color=self.TEXT_PRIMARY,
        )
        self.input_folder_label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))

        self.input_folder_var = ctk.StringVar()
        self.input_folder_entry = ctk.CTkEntry(
            input_row,
            textvariable=self.input_folder_var,
            width=self.PATH_ENTRY_WIDTH,
            fg_color=self.INPUT_BG,
            border_color=self.INPUT_BORDER,
            text_color=self.INPUT_TEXT,
        )
        self.input_folder_entry.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, self.INNER_PAD_X),
        )

        self.input_browse_button = ctk.CTkButton(
            input_row,
            text="",
            width=self.BROWSE_BUTTON_WIDTH,
            command=self._select_input_folder,
            fg_color=self.CONTROL_BG,
            hover_color=self.CONTROL_HOVER,
            text_color=self.CONTROL_TEXT,
        )
        self.input_browse_button.pack(side="left", padx=(0, self.INNER_PAD_X))

        output_row = ctk.CTkFrame(frame, fg_color="transparent")
        output_row.pack(
            fill="x",
            padx=self.INNER_PAD_X,
            pady=(self.INNER_PAD_Y // 2, self.INNER_PAD_Y),
        )

        self.output_folder_label = ctk.CTkLabel(
            output_row,
            text="",
            width=self.FORM_LABEL_WIDTH,
            anchor="w",
            text_color=self.TEXT_PRIMARY,
        )
        self.output_folder_label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))

        self.output_folder_var = ctk.StringVar()
        self.output_folder_entry = ctk.CTkEntry(
            output_row,
            textvariable=self.output_folder_var,
            width=self.PATH_ENTRY_WIDTH,
            fg_color=self.INPUT_BG,
            border_color=self.INPUT_BORDER,
            text_color=self.INPUT_TEXT,
        )
        self.output_folder_entry.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, self.INNER_PAD_X),
        )

        self.output_browse_button = ctk.CTkButton(
            output_row,
            text="",
            width=self.BROWSE_BUTTON_WIDTH,
            command=self._select_output_folder,
            fg_color=self.CONTROL_BG,
            hover_color=self.CONTROL_HOVER,
            text_color=self.CONTROL_TEXT,
        )
        self.output_browse_button.pack(side="left", padx=(0, self.INNER_PAD_X))

    def _build_config_section(self, parent: ctk.CTkFrame) -> None:
        """Build translation/options panel without horizontal clipping."""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            border_width=1,
            border_color=self.CARD_BORDER,
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        frame.pack(fill="x", pady=self.SECTION_PAD_Y)
        self.config_frame = frame

        row0 = ctk.CTkFrame(frame, fg_color="transparent")
        row0.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y, self.INNER_PAD_Y // 2))

        self.theme_mode_label = ctk.CTkLabel(
            row0,
            text="",
            width=self.FORM_LABEL_WIDTH,
            anchor="w",
            text_color=self.TEXT_PRIMARY,
        )
        self.theme_mode_label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))

        self.theme_mode_var = ctk.StringVar(value=self._theme_mode_display())
        self.theme_mode_menu = ctk.CTkOptionMenu(
            row0,
            variable=self.theme_mode_var,
            values=list(self.THEME_MODE_MAP.keys()),
            command=self._on_theme_mode_change,
            width=self.UI_LANGUAGE_MENU_WIDTH,
            fg_color=self.CONTROL_BG,
            button_color=self.CONTROL_BG,
            button_hover_color=self.CONTROL_HOVER,
            text_color=self.CONTROL_TEXT,
        )
        self.theme_mode_menu.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, self.INNER_PAD_X),
        )

        row1 = ctk.CTkFrame(frame, fg_color="transparent")
        row1.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y, self.INNER_PAD_Y // 2))

        self.ui_language_label = ctk.CTkLabel(
            row1,
            text="",
            width=self.FORM_LABEL_WIDTH,
            anchor="w",
            text_color=self.TEXT_PRIMARY,
        )
        self.ui_language_label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))

        self.ui_language_var = ctk.StringVar(value="English")
        self.ui_language_menu = ctk.CTkOptionMenu(
            row1,
            variable=self.ui_language_var,
            values=list(self.UI_LANGUAGE_MAP.keys()),
            command=self._on_ui_language_change,
            width=self.UI_LANGUAGE_MENU_WIDTH,
            fg_color=self.CONTROL_BG,
            button_color=self.CONTROL_BG,
            button_hover_color=self.CONTROL_HOVER,
            text_color=self.CONTROL_TEXT,
        )
        self.ui_language_menu.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, self.INNER_PAD_X),
        )

        row2 = ctk.CTkFrame(frame, fg_color="transparent")
        row2.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y // 2, self.INNER_PAD_Y // 2))

        self.provider_label = ctk.CTkLabel(
            row2,
            text="",
            width=self.FORM_LABEL_WIDTH,
            anchor="w",
            text_color=self.TEXT_PRIMARY,
        )
        self.provider_label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))

        self.provider_var = ctk.StringVar(value="Hybrid (DeepL -> GPT-4o mini)")
        self.provider_menu = ctk.CTkOptionMenu(
            row2,
            variable=self.provider_var,
            values=list(self.PROVIDER_DISPLAY_TO_ID.keys()),
            command=self._on_provider_change,
            width=self.PROVIDER_MENU_WIDTH,
            fg_color=self.CONTROL_BG,
            button_color=self.CONTROL_BG,
            button_hover_color=self.CONTROL_HOVER,
            text_color=self.CONTROL_TEXT,
        )
        self.provider_menu.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, self.INNER_PAD_X),
        )

        row3 = ctk.CTkFrame(frame, fg_color="transparent")
        row3.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y // 2, self.INNER_PAD_Y // 2))

        self.use_claude_review_var = ctk.BooleanVar(value=False)
        self.use_claude_review_checkbox = ctk.CTkCheckBox(
            row3,
            text="",
            variable=self.use_claude_review_var,
            command=self._on_claude_review_toggle,
            text_color=self.TEXT_PRIMARY,
            fg_color=self.PROGRESS_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            border_color=self.CHECKBOX_BORDER,
        )
        self.use_claude_review_checkbox.pack(side="left", padx=self.INNER_PAD_X)

        row4 = ctk.CTkFrame(frame, fg_color="transparent")
        row4.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y // 2, self.INNER_PAD_Y // 2))

        self.target_languages_label = ctk.CTkLabel(
            row4,
            text="",
            text_color=self.TEXT_PRIMARY,
        )
        self.target_languages_label.pack(anchor="w", padx=self.INNER_PAD_X, pady=(0, self.INNER_PAD_Y // 2))

        language_top = ctk.CTkFrame(row4, fg_color="transparent")
        language_top.pack(fill="x", padx=self.INNER_PAD_X)

        self.bengali_var = ctk.BooleanVar(value=True)
        self.bengali_checkbox = ctk.CTkCheckBox(
            language_top,
            text="",
            variable=self.bengali_var,
            text_color=self.TEXT_PRIMARY,
            fg_color=self.PROGRESS_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            border_color=self.CHECKBOX_BORDER,
        )
        self.bengali_checkbox.pack(side="left", padx=(0, self.INNER_PAD_X))

        self.spanish_var = ctk.BooleanVar(value=True)
        self.spanish_checkbox = ctk.CTkCheckBox(
            language_top,
            text="",
            variable=self.spanish_var,
            text_color=self.TEXT_PRIMARY,
            fg_color=self.PROGRESS_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            border_color=self.CHECKBOX_BORDER,
        )
        self.spanish_checkbox.pack(side="left", padx=(0, self.INNER_PAD_X))

        self.wolof_var = ctk.BooleanVar(value=False)
        self.wolof_checkbox = ctk.CTkCheckBox(
            language_top,
            text="",
            variable=self.wolof_var,
            text_color=self.TEXT_PRIMARY,
            fg_color=self.PROGRESS_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            border_color=self.CHECKBOX_BORDER,
        )
        self.wolof_checkbox.pack(side="left", padx=(0, self.INNER_PAD_X))

        language_bottom = ctk.CTkFrame(row4, fg_color="transparent")
        language_bottom.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y // 2, 0))

        self.french_var = ctk.BooleanVar(value=False)
        self.french_checkbox = ctk.CTkCheckBox(
            language_bottom,
            text="",
            variable=self.french_var,
            text_color=self.TEXT_PRIMARY,
            fg_color=self.PROGRESS_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            border_color=self.CHECKBOX_BORDER,
        )
        self.french_checkbox.pack(side="left", padx=(0, self.INNER_PAD_X))

        self.korean_var = ctk.BooleanVar(value=False)
        self.korean_checkbox = ctk.CTkCheckBox(
            language_bottom,
            text="",
            variable=self.korean_var,
            text_color=self.TEXT_PRIMARY,
            fg_color=self.PROGRESS_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            border_color=self.CHECKBOX_BORDER,
        )
        self.korean_checkbox.pack(side="left", padx=(0, self.INNER_PAD_X))

        def build_key_row(label_attr: str, var_attr: str, entry_attr: str) -> None:
            key_row = ctk.CTkFrame(frame, fg_color="transparent")
            key_row.pack(fill="x", padx=self.INNER_PAD_X, pady=(self.INNER_PAD_Y // 2, self.INNER_PAD_Y // 2))

            label = ctk.CTkLabel(
                key_row,
                text="",
                width=self.FORM_LABEL_WIDTH,
                anchor="w",
                text_color=self.TEXT_PRIMARY,
            )
            label.pack(side="left", padx=(self.INNER_PAD_X, self.INNER_PAD_X))
            setattr(self, label_attr, label)

            var = ctk.StringVar()
            setattr(self, var_attr, var)

            entry = ctk.CTkEntry(
                key_row,
                textvariable=var,
                show="*",
                width=self.KEY_ENTRY_WIDTH,
                fg_color=self.INPUT_BG,
                border_color=self.INPUT_BORDER,
                text_color=self.INPUT_TEXT,
            )
            entry.pack(
                side="left",
                fill="x",
                expand=True,
                padx=(0, self.INNER_PAD_X),
            )
            setattr(self, entry_attr, entry)

        build_key_row("google_key_label", "google_key_var", "google_key_entry")
        build_key_row("deepl_key_label", "deepl_key_var", "deepl_key_entry")
        build_key_row("openai_key_label", "openai_key_var", "openai_key_entry")
        build_key_row("claude_key_label", "claude_key_var", "claude_key_entry")

        self._update_key_input_states()

    def _build_file_list_section(self, parent: ctk.CTkFrame) -> None:
        """íŒŒì¼ ëª©ë¡ ì˜ì—­"""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            border_width=1,
            border_color=self.CARD_BORDER,
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        frame.pack(fill="both", expand=True, pady=self.SECTION_PAD_Y)
        self.file_list_frame = frame

        self.file_list_label = ctk.CTkLabel(
            frame,
            text="",
            font=self.SECTION_TITLE_FONT,
            text_color=self.TEXT_PRIMARY,
        )
        self.file_list_label.pack(anchor="w", padx=self.INNER_PAD_X)

        self.file_list_text = ctk.CTkTextbox(
            frame,
            height=self.FILE_LIST_HEIGHT,
            fg_color=self.INPUT_BG,
            border_width=1,
            border_color=self.INPUT_BORDER,
            text_color=self.INPUT_TEXT,
        )
        self.file_list_text.pack(
            fill="both",
            expand=True,
            padx=self.INNER_PAD_X,
            pady=self.INNER_PAD_X
        )
        self.file_list_text.configure(state="disabled")

    def _build_progress_section(self, parent: ctk.CTkFrame) -> None:
        """ì§„í–‰ë¥  ì˜ì—­"""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            border_width=1,
            border_color=self.CARD_BORDER,
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        frame.pack(fill="x", pady=self.SECTION_PAD_Y)
        self.progress_frame = frame

        self.progress_var = ctk.DoubleVar(value=0)
        self.progress_bar = ctk.CTkProgressBar(
            frame,
            variable=self.progress_var,
            width=self.PROGRESS_BAR_WIDTH,
            fg_color=self.PROGRESS_TRACK,
            progress_color=self.PROGRESS_COLOR,
        )
        self.progress_bar.pack(fill="x", padx=self.INNER_PAD_X, pady=self.INNER_PAD_X)

        self.progress_label = ctk.CTkLabel(
            frame,
            text="",
            font=self.CAPTION_FONT,
            text_color=self.TEXT_SECONDARY,
        )
        self.progress_label.pack(anchor="w", padx=self.INNER_PAD_X)

    def _build_button_section(self, parent: ctk.CTkFrame) -> None:
        """ë²„íŠ¼ ì˜ì—­"""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            border_width=1,
            border_color=self.CARD_BORDER,
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        frame.pack(fill="x", pady=self.SECTION_PAD_Y)
        self.button_frame = frame

        self.start_button = ctk.CTkButton(
            frame,
            text="",
            width=self.START_BUTTON_WIDTH,
            fg_color=self.START_BUTTON_COLOR,
            hover_color=self.START_BUTTON_HOVER,
            text_color=("#FFFFFF", "#FFFFFF"),
            command=self._on_translate_start
        )
        self.start_button.pack(side="left", padx=self.INNER_PAD_X)

        self.stop_button = ctk.CTkButton(
            frame,
            text="",
            width=self.STOP_BUTTON_WIDTH,
            state="disabled",
            fg_color=self.STOP_BUTTON_COLOR,
            hover_color=self.STOP_BUTTON_HOVER,
            text_color=self.STOP_BUTTON_TEXT,
            command=self._on_translate_stop
        )
        self.stop_button.pack(side="left", padx=self.INNER_PAD_X)

    def _build_log_section(self, parent: ctk.CTkFrame) -> None:
        """ë¡œê·¸ ì˜ì—­"""
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            border_width=1,
            border_color=self.CARD_BORDER,
            corner_radius=self.CARD_CORNER_RADIUS,
        )
        frame.pack(fill="both", expand=True, pady=self.SECTION_PAD_Y)
        self.log_frame = frame

        self.log_label = ctk.CTkLabel(
            frame,
            text="",
            font=self.SECTION_TITLE_FONT,
            text_color=self.TEXT_PRIMARY,
        )
        self.log_label.pack(anchor="w", padx=self.INNER_PAD_X)

        self.log_text = ctk.CTkTextbox(
            frame,
            height=self.LOG_HEIGHT,
            fg_color=self.INPUT_BG,
            border_width=1,
            border_color=self.INPUT_BORDER,
            text_color=self.INPUT_TEXT,
        )
        self.log_text.pack(
            fill="both",
            expand=True,
            padx=self.INNER_PAD_X,
            pady=self.INNER_PAD_X
        )
        self.log_text.configure(state="disabled")

    def _apply_language(self) -> None:
        """í˜„ìž¬ ì–¸ì–´ í…ìŠ¤íŠ¸ë¥¼ UIì— ë°˜ì˜"""
        self.title(self._t("title"))
        self.header_title_label.configure(text=self._t("title"))
        self.header_subtitle_label.configure(text=self._t("subtitle"))

        if self.welcome_overlay and self.welcome_overlay.winfo_exists():
            self.welcome_badge_label.configure(text=self._t("welcome_badge"))
            self.welcome_title_label.configure(text=self._t("welcome_title"))
            self.welcome_intro_label.configure(text=self._t("welcome_intro"))
            self.welcome_language_label.configure(text=self._t("welcome_language"))
            self.welcome_feature_1_title_label.configure(text=self._t("welcome_feature_1_title"))
            self.welcome_feature_1_desc_label.configure(text=self._t("welcome_feature_1_desc"))
            self.welcome_feature_2_title_label.configure(text=self._t("welcome_feature_2_title"))
            self.welcome_feature_2_desc_label.configure(text=self._t("welcome_feature_2_desc"))
            self.welcome_feature_3_title_label.configure(text=self._t("welcome_feature_3_title"))
            self.welcome_feature_3_desc_label.configure(text=self._t("welcome_feature_3_desc"))
            self.welcome_attribution_title_label.configure(text=self._t("welcome_attribution_title"))
            self.welcome_attribution_line_1_label.configure(text=self._t("welcome_attribution_line_1"))
            self.welcome_attribution_line_2_label.configure(text=self._t("welcome_attribution_line_2"))
            self.welcome_continue_button.configure(text=self._t("welcome_continue"))

        self.input_folder_label.configure(text=self._t("input_folder"))
        self.output_folder_label.configure(text=self._t("output_folder"))
        self.input_browse_button.configure(text=self._t("browse"))
        self.output_browse_button.configure(text=self._t("browse"))

        self.theme_mode_label.configure(text=self._t("theme_mode"))
        self.ui_language_label.configure(text=self._t("ui_language"))
        self.provider_label.configure(text=self._t("provider"))
        self.use_claude_review_checkbox.configure(text=self._t("claude_review"))

        self.target_languages_label.configure(text=self._t("target_languages"))
        self.bengali_checkbox.configure(text=self._t("bengali"))
        self.spanish_checkbox.configure(text=self._t("spanish"))
        self.wolof_checkbox.configure(text=self._t("wolof"))
        self.french_checkbox.configure(text=self._t("french"))
        self.korean_checkbox.configure(text=self._t("korean"))

        self.google_key_label.configure(text=self._t("google_api"))
        self.deepl_key_label.configure(text=self._t("deepl_api"))
        self.openai_key_label.configure(text=self._t("openai_api"))
        self.claude_key_label.configure(text=self._t("claude_api"))

        self.file_list_label.configure(text=self._t("file_list"))
        self.progress_label.configure(text=self._t("waiting"))
        self.start_button.configure(text=self._t("start"))
        self.stop_button.configure(text=self._t("stop"))
        self.log_label.configure(text=self._t("logs"))

    def _on_ui_language_change(self, selected: str) -> None:
        """ì•± ì–¸ì–´ ë³€ê²½"""
        self.ui_language_code = self.UI_LANGUAGE_MAP.get(selected, "en")
        self._apply_language()

    def _on_provider_change(self, selected: str) -> None:
        """ë²ˆì—­ API ì œê³µìž ë³€ê²½"""
        self.translation_provider_id = self.PROVIDER_DISPLAY_TO_ID.get(selected, "hybrid")
        self._update_key_input_states()

    def _on_claude_review_toggle(self) -> None:
        """Claude ë¦¬ë·° ì˜µì…˜ ë³€ê²½"""
        self._update_key_input_states()

    def _set_entry_state(self, entry: ctk.CTkEntry, enabled: bool) -> None:
        """ìž…ë ¥ í•„ë“œ ìƒíƒœ ì„¤ì •"""
        entry.configure(state="normal" if enabled else "disabled")

    def _update_key_input_states(self) -> None:
        """ì„ íƒí•œ ì œê³µìž/ì˜µì…˜ì— ë”°ë¼ API í‚¤ ìž…ë ¥ì¹¸ í™œì„±í™”"""
        provider = self.translation_provider_id
        is_hybrid = provider == "hybrid"
        self._set_entry_state(self.google_key_entry, is_hybrid or provider == "google")
        self._set_entry_state(self.deepl_key_entry, is_hybrid or provider == "deepl")
        self._set_entry_state(self.openai_key_entry, is_hybrid or provider == "openai")
        self._set_entry_state(
            self.claude_key_entry,
            self.use_claude_review_var.get()
        )

    def _select_input_folder(self) -> None:
        """ìž…ë ¥ í´ë” ì„ íƒ"""
        folder = filedialog.askdirectory(title=self._t("input_dialog_title"))
        if folder:
            self.input_folder_var.set(folder)
            self._load_file_list()

    def _select_output_folder(self) -> None:
        """ì¶œë ¥ í´ë” ì„ íƒ"""
        folder = filedialog.askdirectory(title=self._t("output_dialog_title"))
        if folder:
            self.output_folder_var.set(folder)

    def _load_file_list(self) -> None:
        """í´ë”ì—ì„œ íŒŒì¼ ëª©ë¡ ë¡œë“œ"""
        input_folder = self.input_folder_var.get()
        if not input_folder:
            messagebox.showwarning(self._t("warning_title"), self._t("select_input_warning"))
            return

        files, unsupported_files = FileScanner.scan_folder_with_report(input_folder)
        self.files = files

        self.file_list_text.configure(state="normal")
        self.file_list_text.delete("1.0", "end")
        for file_item in self.files:
            self.file_list_text.insert(
                "end",
                f"{file_item.filename} ({file_item.format.value})\n"
            )
        if unsupported_files:
            self.file_list_text.insert("end", f"\n{self._t('unsupported_header')}\n")
            for unsupported_path in unsupported_files:
                self.file_list_text.insert("end", f"- {unsupported_path}\n")
        self.file_list_text.configure(state="disabled")

        logger.info(
            "íŒŒì¼ ëª©ë¡ ë¡ë“œ: ì§€ì›=%d, ë¯¸ì§€ì›(ì¶”ì )=%d",
            len(self.files),
            len(unsupported_files),
        )

    def _on_translate_start(self) -> None:
        """ë²ˆì—­ ì‹œìž‘"""
        if not self.input_folder_var.get():
            messagebox.showwarning(self._t("warning_title"), self._t("select_input_warning"))
            return

        if not self.output_folder_var.get():
            messagebox.showwarning(self._t("warning_title"), self._t("select_output_warning"))
            return

        self.set_running(True)

        if self.on_translate_start:
            self.on_translate_start()

    def _on_translate_stop(self) -> None:
        """ë²ˆì—­ ì¤‘ì§€"""
        # ì¤‘ì§€ ìš”ì²­ ì§í›„ì—ëŠ” ì¤‘ë³µ í´ë¦­ë§Œ ë§‰ê³ , ì‹œìž‘ ë²„íŠ¼ì€ ìž‘ì—… ì¢…ë£Œ ì‹œê¹Œì§€ ë¹„í™œì„± ìœ ì§€
        self.stop_button.configure(state="disabled")

        if self.on_translate_stop:
            self.on_translate_stop()

    def add_log(self, message: str) -> None:
        """ë¡œê·¸ ì¶”ê°€"""
        if threading.get_ident() != self._ui_thread_id:
            self.run_on_ui_thread(self.add_log, message)
            return

        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def clear_api_keys(self) -> None:
        """API í‚¤ ìž…ë ¥ê°’ ë©”ëª¨ë¦¬ì—ì„œ ì œê±°"""
        self.google_key_var.set("")
        self.deepl_key_var.set("")
        self.openai_key_var.set("")
        self.claude_key_var.set("")

    def update_progress(self, current: int, total: int, message: str = "") -> None:
        """ì§„í–‰ë¥  ì—…ë°ì´íŠ¸"""
        if threading.get_ident() != self._ui_thread_id:
            self.run_on_ui_thread(self.update_progress, current, total, message)
            return

        if total > 0:
            self.progress_var.set(current / total)

        label_text = f"{current}/{total}"
        if message:
            label_text += f" - {message}"

        self.progress_label.configure(text=label_text)

    def set_running(self, is_running: bool) -> None:
        """ë²ˆì—­ ì‹¤í–‰ ìƒíƒœì— ë§žê²Œ ë²„íŠ¼ ìƒíƒœ ë°˜ì˜"""
        if threading.get_ident() != self._ui_thread_id:
            self.run_on_ui_thread(self.set_running, is_running)
            return

        if is_running:
            self.start_button.configure(state="disabled")
            self.stop_button.configure(state="normal")
        else:
            self.start_button.configure(state="normal")
            self.stop_button.configure(state="disabled")

    def finish_translation(self) -> None:
        """ë²ˆì—­ ì¢…ë£Œ UI ìƒíƒœë¡œ ë³µê·€"""
        self.set_running(False)

    def run_on_ui_thread(self, callback: Callable, *args, **kwargs) -> None:
        """ë°±ê·¸ë¼ìš´ë“œ ìŠ¤ë ˆë“œì—ì„œ UI ìŠ¤ë ˆë“œë¡œ ìž‘ì—… ì „ë‹¬"""
        if threading.get_ident() == self._ui_thread_id:
            callback(*args, **kwargs)
            return
        self._ui_queue.put((callback, args, kwargs))

    def _process_ui_queue(self) -> None:
        """ëŒ€ê¸° ì¤‘ì¸ UI ìž‘ì—… ì²˜ë¦¬"""
        try:
            while True:
                callback, args, kwargs = self._ui_queue.get_nowait()
                callback(*args, **kwargs)
        except queue.Empty:
            pass
        finally:
            self.after(self.UI_POLL_MS, self._process_ui_queue)

    def get_selected_languages(self) -> list[TargetLanguage]:
        """ì„ íƒëœ ì–¸ì–´ ë°˜í™˜"""
        languages = []
        if self.bengali_var.get():
            languages.append(TargetLanguage.BENGALI)
        if self.spanish_var.get():
            languages.append(TargetLanguage.SPANISH)
        if self.wolof_var.get():
            languages.append(TargetLanguage.WOLOF)
        if self.french_var.get():
            languages.append(TargetLanguage.FRENCH)
        if self.korean_var.get():
            languages.append(TargetLanguage.KOREAN)
        return languages

    def get_config(self) -> dict:
        """ì„¤ì • ë°˜í™˜ (í‚¤ëŠ” ë©”ëª¨ë¦¬ì—ì„œë§Œ ì‚¬ìš©, ì €ìž¥í•˜ì§€ ì•ŠìŒ)"""
        return {
            "input_folder": self.input_folder_var.get(),
            "output_folder": self.output_folder_var.get(),
            "translation_provider": self.translation_provider_id,
            "google_key": self.google_key_var.get(),
            "deepl_key": self.deepl_key_var.get(),
            "openai_key": self.openai_key_var.get(),
            "claude_key": self.claude_key_var.get(),
            "use_claude_review": self.use_claude_review_var.get(),
            "ui_language": self.ui_language_code,
        }

