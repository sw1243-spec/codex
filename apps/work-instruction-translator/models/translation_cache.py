"""번역 캐시 및 용어집 데이터 모델"""
from dataclasses import dataclass, field
from datetime import datetime
from .file_item import TargetLanguage


@dataclass
class TranslationCache:
    """번역 캐시 - 동일 문장 재번역 방지"""
    source_text_hash: str  # SHA256 해시
    source_text: str
    target_language: TargetLanguage
    translated_text: str
    created_at: datetime = field(default_factory=datetime.now)


@dataclass
class GlossaryEntry:
    """용어집 항목"""
    english: str
    bengali: str
    spanish: str
    wolof: str = ""
    french: str = ""
    korean: str = ""
