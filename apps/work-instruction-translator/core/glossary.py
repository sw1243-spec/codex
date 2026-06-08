"""용어집 관리"""
from pathlib import Path
from typing import List
import csv
from models.file_item import TargetLanguage
from models.translation_cache import GlossaryEntry
from utils.logger import get_logger

logger = get_logger(__name__)


class Glossary:
    """기술 용어 관리"""

    LANGUAGE_FIELD_MAP = {
        TargetLanguage.BENGALI: "bengali",
        TargetLanguage.SPANISH: "spanish",
        TargetLanguage.WOLOF: "wolof",
        TargetLanguage.FRENCH: "french",
        TargetLanguage.KOREAN: "korean",
    }

    def __init__(self, glossary_file: str | None = None):
        """초기화

        Args:
            glossary_file: 용어집 CSV 파일 경로 (기본값: data/glossary.csv)
        """
        if glossary_file is None:
            glossary_file = str(Path(__file__).parent.parent / "data" / "glossary.csv")

        self.glossary_file = glossary_file
        self.entries: List[GlossaryEntry] = []
        self._load_glossary()

    def _load_glossary(self) -> None:
        """CSV 파일에서 용어집 로드"""
        glossary_path = Path(self.glossary_file)

        if not glossary_path.exists():
            logger.warning(f"용어집 파일이 없습니다: {self.glossary_file}")
            return

        try:
            # UTF-8 BOM이 포함된 CSV도 안전하게 로드
            with open(glossary_path, "r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    entry = GlossaryEntry(
                        english=row.get("english", "").strip(),
                        bengali=row.get("bengali", "").strip(),
                        spanish=row.get("spanish", "").strip(),
                        wolof=row.get("wolof", "").strip(),
                        french=row.get("french", "").strip(),
                        korean=row.get("korean", "").strip(),
                    )
                    if entry.english:
                        self.entries.append(entry)

            logger.info(f"용어집 로드 완료: {len(self.entries)}개 항목")

        except Exception as e:
            logger.error(f"용어집 로드 실패: {e}")

    def save(self) -> bool:
        """용어집을 CSV 파일로 저장

        Returns:
            bool: 성공 여부
        """
        try:
            glossary_path = Path(self.glossary_file)
            glossary_path.parent.mkdir(parents=True, exist_ok=True)

            with open(glossary_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(
                    f,
                    fieldnames=[
                        "english",
                        "bengali",
                        "spanish",
                        "wolof",
                        "french",
                        "korean",
                    ]
                )
                writer.writeheader()
                for entry in self.entries:
                    writer.writerow({
                        "english": entry.english,
                        "bengali": entry.bengali,
                        "spanish": entry.spanish,
                        "wolof": entry.wolof,
                        "french": entry.french,
                        "korean": entry.korean,
                    })

            logger.info(f"용어집 저장 완료: {glossary_path}")
            return True

        except Exception as e:
            logger.error(f"용어집 저장 실패: {e}")
            return False

    def add_entry(
        self,
        english: str,
        bengali: str = "",
        spanish: str = "",
        wolof: str = "",
        french: str = "",
        korean: str = "",
    ) -> bool:
        """용어집에 항목 추가

        Args:
            english: 영어
            bengali: 뱅골어
            spanish: 스페니쉬
            wolof: 월로프어
            french: 프랑스어
            korean: 한국어

        Returns:
            bool: 성공 여부
        """
        if not english:
            logger.warning("영어 용어가 비어있습니다")
            return False

        # 중복 확인
        if any(e.english.lower() == english.lower() for e in self.entries):
            logger.warning(f"이미 존재하는 용어입니다: {english}")
            return False

        entry = GlossaryEntry(
            english=english,
            bengali=bengali,
            spanish=spanish,
            wolof=wolof,
            french=french,
            korean=korean,
        )
        self.entries.append(entry)
        logger.debug(f"용어 추가: {english}")
        return True

    def get_entry(self, english: str) -> GlossaryEntry | None:
        """영어로 용어 검색

        Args:
            english: 영어 용어

        Returns:
            GlossaryEntry | None: 발견된 항목 또는 None
        """
        for entry in self.entries:
            if entry.english.lower() == english.lower():
                return entry
        return None

    def get_translation(
        self,
        english: str,
        target_language: TargetLanguage
    ) -> str | None:
        """용어의 번역 조회

        Args:
            english: 영어 용어
            target_language: 목표 언어

        Returns:
            str | None: 번역된 용어 또는 None
        """
        entry = self.get_entry(english)
        if not entry:
            return None

        field_name = self.LANGUAGE_FIELD_MAP.get(target_language)
        if not field_name:
            return None

        translation = getattr(entry, field_name, "")
        return translation if translation else None

    def get_glossary_for_claude(self, target_language: TargetLanguage) -> List[dict]:
        """Claude API 호출용 용어집 포맷팅

        Args:
            target_language: 목표 언어

        Returns:
            List[dict]: [{english, <target-language-field>}, ...]
        """
        field_name = self.LANGUAGE_FIELD_MAP.get(target_language)
        if not field_name:
            return []

        return [
            {"english": e.english, field_name: getattr(e, field_name)}
            for e in self.entries if getattr(e, field_name)
        ]

    def find_entries_in_text(self, text: str) -> List[GlossaryEntry]:
        """텍스트에 포함된 용어 찾기

        Args:
            text: 검색 텍스트

        Returns:
            List[GlossaryEntry]: 텍스트에 포함된 용어 리스트
        """
        text_lower = text.lower()
        found = []

        for entry in self.entries:
            if entry.english.lower() in text_lower:
                found.append(entry)

        return found
