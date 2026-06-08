"""DeepL Translation API 클라이언트"""
from typing import List
import requests
from .logger import get_logger
from .translation_errors import TranslationServiceError
from .http_client import post_json_with_retry

logger = get_logger(__name__)


class DeepLClient:
    """DeepL API를 통한 번역"""

    FREE_ENDPOINT = "https://api-free.deepl.com/v2/translate"
    PRO_ENDPOINT = "https://api.deepl.com/v2/translate"

    TARGET_LANGUAGE_MAP = {
        "bn": "BN",
        "es": "ES",
        "wo": "WO",
        "fr": "FR",
        "ko": "KO",
    }
    REQUEST_TIMEOUT = 45
    MAX_RETRIES = 2

    def __init__(self, api_key: str):
        """초기화

        Args:
            api_key: DeepL API 키
        """
        self.api_key = api_key
        self.session = requests.Session()

    def _get_endpoint(self) -> str:
        """API 키 타입에 따라 엔드포인트 선택"""
        if self.api_key.endswith(":fx"):
            return self.FREE_ENDPOINT
        return self.PRO_ENDPOINT

    def translate(
        self,
        texts: List[str],
        target_language: str,
        source_language: str = "en"
    ) -> List[str]:
        """텍스트 번역"""
        if not texts:
            return []

        target_code = self.TARGET_LANGUAGE_MAP.get(target_language.lower())
        if not target_code:
            raise TranslationServiceError(f"DeepL unsupported target language: {target_language}")

        endpoint = self._get_endpoint()
        headers = {
            "Authorization": f"DeepL-Auth-Key {self.api_key}",
            "Content-Type": "application/json",
        }
        payload = {
            "text": texts,
            "source_lang": source_language.upper(),
            "target_lang": target_code,
        }

        if not self.api_key:
            raise TranslationServiceError("DeepL API key is missing")

        try:
            response = post_json_with_retry(
                self.session,
                endpoint,
                headers=headers,
                payload=payload,
                timeout=self.REQUEST_TIMEOUT,
                max_retries=self.MAX_RETRIES,
                logger=logger,
                context="deepl_translate",
            )
            data = response.json()
            translated = [
                item.get("text", "")
                for item in data.get("translations", [])
            ]

            if len(translated) != len(texts):
                raise TranslationServiceError(
                    f"DeepL response count mismatch: expected={len(texts)}, got={len(translated)}"
                )

            return translated

        except requests.RequestException as e:
            logger.error(f"DeepL 번역 요청 실패: {e}")
            raise TranslationServiceError(f"DeepL request failed: {e}") from e
        except Exception as e:
            logger.error(f"DeepL 번역 실패: {e}")
            raise TranslationServiceError(f"DeepL translation failed: {e}") from e

    def batch_translate(
        self,
        texts: List[str],
        target_language: str,
        source_language: str = "en",
        batch_size: int = 50
    ) -> List[str]:
        """배치 번역"""
        all_results: List[str] = []

        for i in range(0, len(texts), batch_size):
            batch = texts[i:i + batch_size]
            logger.debug(
                f"DeepL 배치 번역: {i + 1}-{min(i + batch_size, len(texts))}/{len(texts)}"
            )
            all_results.extend(self.translate(batch, target_language, source_language))

        return all_results
