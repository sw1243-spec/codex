"""Google Cloud Translation API 클라이언트"""
from typing import List
import html
import requests
from .logger import get_logger
from .translation_errors import TranslationServiceError
from .http_client import post_json_with_retry

logger = get_logger(__name__)


class GoogleTranslateClient:
    """Google Cloud Translation API를 통한 번역"""

    API_URL = "https://translation.googleapis.com/language/translate/v2"
    REQUEST_TIMEOUT = 45
    MAX_RETRIES = 2

    def __init__(self, api_key: str):
        """초기화

        Args:
            api_key: Google Cloud API 키
        """
        self.api_key = api_key
        self.client = None
        self.session = requests.Session()
        self._initialize_client()

    def _initialize_client(self) -> None:
        """Google Translate 클라이언트 초기화"""
        try:
            logger.info("Google Translate 클라이언트 초기화 완료")
        except Exception as e:
            logger.error(f"Google Translate 클라이언트 초기화 실패: {e}")

    def translate(
        self,
        texts: List[str],
        target_language: str,
        source_language: str = "en"
    ) -> List[str]:
        """텍스트 번역

        Args:
            texts: 번역할 텍스트 리스트
            target_language: 목표 언어 코드 (bn, es, wo, fr, ko)
            source_language: 원본 언어 코드 (기본값: en)

        Returns:
            List[str]: 번역된 텍스트 리스트
        """
        if not texts:
            return []

        if not self.api_key:
            raise TranslationServiceError("Google API key is missing")

        try:
            response = post_json_with_retry(
                self.session,
                self.API_URL,
                params={"key": self.api_key},
                payload={
                    "q": texts,
                    "target": target_language,
                    "source": source_language,
                    "format": "text",
                },
                timeout=self.REQUEST_TIMEOUT,
                max_retries=self.MAX_RETRIES,
                logger=logger,
                context="google_translate",
            )
            data = response.json()
            translations = data.get("data", {}).get("translations", [])
            translated = [
                html.unescape(item.get("translatedText", ""))
                for item in translations
            ]

            if len(translated) != len(texts):
                raise TranslationServiceError(
                    f"Google response count mismatch: expected={len(texts)}, got={len(translated)}"
                )

            return translated

        except requests.RequestException as e:
            logger.error(f"Google 번역 요청 실패: {e}")
            raise TranslationServiceError(f"Google request failed: {e}") from e
        except Exception as e:
            logger.error(f"Google 번역 처리 실패: {e}")
            raise TranslationServiceError(f"Google translation failed: {e}") from e

    def batch_translate(
        self,
        texts: List[str],
        target_language: str,
        source_language: str = "en",
        batch_size: int = 128
    ) -> List[str]:
        """배치 번역 (Google API의 배치 처리)

        Args:
            texts: 번역할 텍스트 리스트
            target_language: 목표 언어 코드
            source_language: 원본 언어 코드
            batch_size: 한 번에 처리할 텍스트 수

        Returns:
            List[str]: 번역된 텍스트 리스트
        """
        all_results = []

        for i in range(0, len(texts), batch_size):
            batch = texts[i:i + batch_size]
            logger.debug(f"배치 번역: {i + 1}-{min(i + batch_size, len(texts))}/{len(texts)}")
            results = self.translate(batch, target_language, source_language)
            all_results.extend(results)

        return all_results
