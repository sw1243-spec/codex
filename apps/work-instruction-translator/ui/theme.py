"""UI theme tokens shared across the Tk workspace."""

from typing import Final

# Geometry
WINDOW_SIZE: Final[str] = "1280x860"
LEFT_PANEL_WIDTH: Final[int] = 620

# Spacing (8pt rhythm)
OUTER_PAD: Final[int] = 16
SECTION_PAD_Y: Final[int] = 14
INNER_PAD_X: Final[int] = 14
INNER_PAD_Y: Final[int] = 8

# Sizes
PATH_ENTRY_WIDTH: Final[int] = 300
KEY_ENTRY_WIDTH: Final[int] = 340
BROWSE_BUTTON_WIDTH: Final[int] = 102
START_BUTTON_WIDTH: Final[int] = 230
STOP_BUTTON_WIDTH: Final[int] = 170
PROGRESS_BAR_WIDTH: Final[int] = 580
FILE_LIST_HEIGHT: Final[int] = 230
LOG_HEIGHT: Final[int] = 176
UI_LANGUAGE_MENU_WIDTH: Final[int] = 156
PROVIDER_MENU_WIDTH: Final[int] = 235
CARD_CORNER_RADIUS: Final[int] = 10
HEADER_CORNER_RADIUS: Final[int] = 10
HEADER_PAD_X: Final[int] = 16
HEADER_PAD_TOP: Final[int] = 16
HEADER_PAD_BOTTOM: Final[int] = 16
HEADER_SUBTITLE_TOP_GAP: Final[int] = 5
UI_POLL_MS: Final[int] = 50
FORM_LABEL_WIDTH: Final[int] = 150

# Fonts
SECTION_TITLE_FONT: Final[tuple[str, int, str]] = ("Segoe UI", 16, "bold")
CAPTION_FONT: Final[tuple[str, int]] = ("Segoe UI", 13)
HEADER_TITLE_FONT: Final[tuple[str, int, str]] = ("Segoe UI", 34, "bold")
HEADER_SUBTITLE_FONT: Final[tuple[str, int]] = ("Segoe UI", 15)

# Core palette (Light, Dark) aligned to startup page direction
APP_BG: Final[tuple[str, str]] = ("#ECF2FF", "#02050D")
CARD_BG: Final[tuple[str, str]] = ("#FFFFFF", "#0A1222")
CARD_BORDER: Final[tuple[str, str]] = ("#D7E1F5", "#1C2C49")
HEADER_BG: Final[tuple[str, str]] = ("#F4F8FF", "#0C1730")
HEADER_FG: Final[tuple[str, str]] = ("#162C5C", "#EBF1FF")
HEADER_SUB_FG: Final[tuple[str, str]] = ("#4A6190", "#A9B8DA")
TEXT_PRIMARY: Final[tuple[str, str]] = ("#11224B", "#E6EDFF")
TEXT_SECONDARY: Final[tuple[str, str]] = ("#576A93", "#99A8C8")

# Interactive tokens
INPUT_BG: Final[tuple[str, str]] = ("#F9FBFF", "#111E39")
INPUT_BORDER: Final[tuple[str, str]] = ("#C4D3EE", "#2A406E")
INPUT_TEXT: Final[tuple[str, str]] = ("#14295A", "#EAF0FF")
CONTROL_BG: Final[tuple[str, str]] = ("#F4F8FF", "#152440")
CONTROL_HOVER: Final[tuple[str, str]] = ("#E9F0FF", "#1A2D52")
CONTROL_TEXT: Final[tuple[str, str]] = ("#173068", "#E7EEFF")
PROGRESS_TRACK: Final[tuple[str, str]] = ("#DCE6FA", "#1B2D4F")
PROGRESS_COLOR: Final[tuple[str, str]] = ("#3A71FF", "#5A86FF")
START_BUTTON_COLOR: Final[tuple[str, str]] = ("#3B6FFF", "#4C7DFF")
START_BUTTON_HOVER: Final[tuple[str, str]] = ("#2F63F0", "#426FEC")
STOP_BUTTON_COLOR: Final[tuple[str, str]] = ("#E5ECFB", "#22385E")
STOP_BUTTON_HOVER: Final[tuple[str, str]] = ("#D8E3F8", "#2B4572")
STOP_BUTTON_TEXT: Final[tuple[str, str]] = ("#24457F", "#D4E2FF")
CHECKBOX_BORDER: Final[tuple[str, str]] = ("#AFC2E8", "#3A5691")
