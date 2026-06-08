"""Anthropic Claude API 클라이언트"""
from typing import List
from models.file_item import TargetLanguage
from .logger import get_logger

logger = get_logger(__name__)


class ClaudeClient:
    """Anthropic Claude API를 통한 기술 용어 교정"""

    def __init__(self, api_key: str):
        """초기화

        Args:
            api_key: Anthropic API 키
        """
        self.api_key = api_key
        self.client = None
        self._initialize_client()

    def _initialize_client(self) -> None:
        """Claude 클라이언트 초기화"""
        try:
            # TODO: Anthropic 클라이언트 초기화
            # from anthropic import Anthropic
            # self.client = Anthropic(api_key=self.api_key)
            logger.info("Claude 클라이언트 초기화 완료")
        except Exception as e:
            logger.error(f"Claude 클라이언트 초기화 실패: {e}")

    def review_terminology(
        self,
        original_text: str,
        translated_text: str,
        target_language: TargetLanguage,
        glossary_entries: List[dict] | None = None
    ) -> str:
        """기술 용어 교정 (Claude API)

        Args:
            original_text: 원본 영문 텍스트
            translated_text: 기계 번역된 텍스트
            target_language: 목표 언어
            glossary_entries: 용어집 항목 리스트

        Returns:
            str: 교정된 번역 텍스트
        """
        if not glossary_entries:
            glossary_entries = []

        try:
            # TODO: 실제 Claude API 호출 구현
            # 시스템 프롬프트
            system_prompt = self._get_review_prompt(
                target_language,
                glossary_entries
            )

            # user_message = f"""
            # Original English: {original_text}
            # Machine-translated text: {translated_text}
            #
            # Please review and fix any incorrect technical terms.
            # Return ONLY the corrected text, nothing else.
            # """

            # response = self.client.messages.create(
            #     model="claude-sonnet-4-20250514",
            #     max_tokens=1000,
            #     system=system_prompt,
            #     messages=[{"role": "user", "content": user_message}]
            # )

            # return response.content[0].text

            logger.warning("Claude API 호출이 아직 구현되지 않았습니다")
            return translated_text  # 임시: 번역문 그대로 반환

        except Exception as e:
            logger.error(f"Claude API 호출 중 오류: {e}")
            return translated_text

    def _get_review_prompt(
        self,
        target_language: TargetLanguage,
        glossary_entries: List[dict]
    ) -> str:
        """리뷰 프롬프트 생성

        Args:
            target_language: 목표 언어
            glossary_entries: 용어집 항목

        Returns:
            str: 시스템 프롬프트
        """
        language_names = {
            TargetLanguage.BENGALI: "Bengali",
            TargetLanguage.SPANISH: "Spanish",
            TargetLanguage.WOLOF: "Wolof",
            TargetLanguage.FRENCH: "French",
            TargetLanguage.KOREAN: "Korean",
        }
        glossary_field_map = {
            TargetLanguage.BENGALI: "bengali",
            TargetLanguage.SPANISH: "spanish",
            TargetLanguage.WOLOF: "wolof",
            TargetLanguage.FRENCH: "french",
            TargetLanguage.KOREAN: "korean",
        }

        lang_name = language_names.get(target_language, target_language.name.title())
        glossary_field = glossary_field_map.get(target_language)

        glossary_text = ""
        if glossary_entries and glossary_field:
            glossary_text = "Glossary:\n"
            for entry in glossary_entries:
                if glossary_field in entry:
                    glossary_text += f"  {entry['english']} → {entry[glossary_field]}\n"

        return f"""You are a technical terminology reviewer for manufacturing work instructions.

Your job:
- Check if technical terms are translated correctly per the glossary.
- Fix any mistranslated technical terms, safety warnings, or measurement units.
- Do NOT rewrite the entire sentence. Only fix incorrect technical terms.
- If the translation is already correct, return it unchanged.
- Return ONLY the corrected text, nothing else.

Target Language: {lang_name}

{glossary_text}"""

    def batch_review(
        self,
        segments: List[dict],
        target_language: TargetLanguage,
        glossary_entries: List[dict] | None = None
    ) -> List[str]:
        """배치 기술 용어 교정

        Args:
            segments: {원본, 번역본} 세그먼트 리스트
            target_language: 목표 언어
            glossary_entries: 용어집 항목

        Returns:
            List[str]: 교정된 텍스트 리스트
        """
        results = []

        for i, segment in enumerate(segments, 1):
            logger.debug(f"Claude 교정: {i}/{len(segments)}")
            corrected = self.review_terminology(
                segment["original"],
                segment["translated"],
                target_language,
                glossary_entries
            )
            results.append(corrected)

        return results
