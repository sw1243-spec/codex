"""íŒŒì¼ ë° í…ìŠ¤íŠ¸ ì„¸ê·¸ë¨¼íŠ¸ ë°ì´í„° ëª¨ë¸"""
from dataclasses import dataclass, field
from enum import Enum
from typing import Optional


class FileFormat(Enum):
    """ì§€ì›í•˜ëŠ” íŒŒì¼ í˜•ì‹"""
    DOCX = "docx"
    PPTX = "pptx"
    XLSX = "xlsx"
    PDF = "pdf"


class TranslationStatus(Enum):
    """ë²ˆì—­ ìƒíƒœ"""
    PENDING = "ëŒ€ê¸°"
    EXTRACTING = "ì¶”ì¶œ ì¤‘"
    TRANSLATING = "ë²ˆì—­ ì¤‘"
    INSERTING = "ì‚½ìž… ì¤‘"
    DONE = "ì™„ë£Œ"
    ERROR = "ì˜¤ë¥˜"


class TargetLanguage(Enum):
    """ëª©í‘œ ì–¸ì–´"""
    BENGALI = "bn"
    SPANISH = "es"
    WOLOF = "wo"
    FRENCH = "fr"
    KOREAN = "ko"


class TranslationProvider(Enum):
    """Translation provider"""
    HYBRID = "hybrid"
    DEEPL = "deepl"
    GOOGLE = "google"
    OPENAI = "openai"


@dataclass
class FileItem:
    """íŒŒì¼ í•­ëª© ì •ë³´"""
    path: str
    filename: str
    format: FileFormat
    status: TranslationStatus = TranslationStatus.PENDING
    selected: bool = True
    error_message: Optional[str] = None


@dataclass
class TextSegment:
    """ì›ë³¸ íŒŒì¼ì—ì„œ ì¶”ì¶œí•œ í…ìŠ¤íŠ¸ ì¡°ê° (ìœ„ì¹˜ ì •ë³´ í¬í•¨)"""
    id: str  # ê³ ìœ  ì‹ë³„ìž
    original_text: str  # ì›ë³¸ í…ìŠ¤íŠ¸
    translated_text: str = ""  # ë²ˆì—­ëœ í…ìŠ¤íŠ¸
    location: dict = field(default_factory=dict)
    # location ì˜ˆì‹œ:
    #   DOCX: {"paragraph_index": 5, "run_index": 0}
    #   PPTX: {"slide_index": 2, "shape_index": 1, "paragraph_index": 0}
    #   XLSX: {"sheet": "Sheet1", "cell": "B3"}

