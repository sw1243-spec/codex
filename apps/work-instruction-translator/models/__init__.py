"""데이터 모델 모듈"""
from .file_item import (
    FileFormat,
    TranslationStatus,
    TargetLanguage,
    TranslationProvider,
    FileItem,
    TextSegment,
)
from .translation_cache import TranslationCache, GlossaryEntry

__all__ = [
    "FileFormat",
    "TranslationStatus",
    "TargetLanguage",
    "TranslationProvider",
    "FileItem",
    "TextSegment",
    "TranslationCache",
    "GlossaryEntry",
]
