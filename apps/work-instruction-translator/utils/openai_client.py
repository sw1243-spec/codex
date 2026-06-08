"""OpenAI translation and review client."""

from typing import List
import json
import re

import requests

from .http_client import post_json_with_retry
from .logger import get_logger
from .translation_errors import TranslationServiceError

logger = get_logger(__name__)


class OpenAITranslateClient:
    """OpenAI Chat Completions API wrapper for translation/review."""

    API_URL = "https://api.openai.com/v1/chat/completions"
    REQUEST_TIMEOUT = 60
    MAX_RETRIES = 2

    LANGUAGE_NAME_MAP = {
        "bn": "Bengali",
        "es": "Spanish",
        "wo": "Wolof",
        "fr": "French",
        "ko": "Korean",
    }

    def __init__(
        self,
        api_key: str,
        model: str = "gpt-4o",
        review_model: str = "gpt-4o-mini",
    ):
        """Initialize client.

        Args:
            api_key: OpenAI API key.
            model: Default model for direct translation.
            review_model: Model for second-pass refinement.
        """
        self.api_key = api_key
        self.model = model
        self.review_model = review_model
        self.session = requests.Session()

    def _parse_translations(self, content: str, expected_count: int) -> List[str]:
        """Extract translation array from model response content."""
        parsed = None
        try:
            parsed = json.loads(content)
        except json.JSONDecodeError:
            match = re.search(r"\{[\s\S]*\}", content)
            if match:
                parsed = json.loads(match.group(0))

        if isinstance(parsed, list):
            translations = parsed
        elif isinstance(parsed, dict):
            translations = parsed.get("translations")
        else:
            translations = None

        if not isinstance(translations, list):
            raise ValueError("Could not find a translation array in the response")

        result = [str(item) for item in translations]
        if len(result) != expected_count:
            raise ValueError(
                f"translation count mismatch: expected={expected_count}, got={len(result)}"
            )
        return result

    def _request_translations(
        self,
        system_prompt: str,
        user_prompt: str,
        expected_count: int,
        model: str,
        context: str,
    ) -> List[str]:
        """Call OpenAI chat endpoint and parse strict JSON translations."""
        if not self.api_key:
            raise TranslationServiceError("OpenAI API key is missing")

        payload = {
            "model": model,
            "temperature": 0,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
        }
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json",
        }

        try:
            response = post_json_with_retry(
                self.session,
                self.API_URL,
                headers=headers,
                payload=payload,
                timeout=self.REQUEST_TIMEOUT,
                max_retries=self.MAX_RETRIES,
                logger=logger,
                context=context,
            )
            data = response.json()
            content = data["choices"][0]["message"]["content"]
            return self._parse_translations(content, expected_count)

        except requests.RequestException as error:
            logger.error("OpenAI request failed: %s", error)
            raise TranslationServiceError(f"OpenAI request failed: {error}") from error
        except Exception as error:
            logger.error("OpenAI processing failed: %s", error)
            raise TranslationServiceError(f"OpenAI processing failed: {error}") from error

    def translate(
        self,
        texts: List[str],
        target_language: str,
        source_language: str = "en",
    ) -> List[str]:
        """Translate source texts into target language."""
        if not texts:
            return []

        target_name = self.LANGUAGE_NAME_MAP.get(target_language.lower(), target_language)
        source_name = "English" if source_language.lower() == "en" else source_language

        system_prompt = (
            "You are a professional technical translator.\n"
            f"Translate from {source_name} to {target_name}.\n"
            "Rules:\n"
            "- Keep part numbers, product codes, and measurement units unchanged.\n"
            "- Preserve original meaning and technical precision.\n"
            "- Return strict JSON only.\n"
            "- Output format: {\"translations\": [\"...\", \"...\"]}\n"
            "- The number and order must match the input."
        )
        user_prompt = "Translate these strings:\n" + json.dumps(texts, ensure_ascii=False)

        return self._request_translations(
            system_prompt=system_prompt,
            user_prompt=user_prompt,
            expected_count=len(texts),
            model=self.model,
            context="openai_translate",
        )

    def refine_translations(
        self,
        original_texts: List[str],
        draft_translations: List[str],
        target_language: str,
        source_language: str = "en",
    ) -> List[str]:
        """Refine draft translations for field-natural quality using GPT-4o mini."""
        if not original_texts:
            return []
        if len(original_texts) != len(draft_translations):
            raise TranslationServiceError(
                f"review input count mismatch: original={len(original_texts)}, draft={len(draft_translations)}"
            )

        target_name = self.LANGUAGE_NAME_MAP.get(target_language.lower(), target_language)
        source_name = "English" if source_language.lower() == "en" else source_language

        review_pairs = [
            {"source": source_text, "draft": draft_text}
            for source_text, draft_text in zip(original_texts, draft_translations)
        ]

        system_prompt = (
            "You are a bilingual QA editor for technical work instructions.\n"
            f"Source language: {source_name}\n"
            f"Target language: {target_name}\n"
            "Refine the given draft translations so they sound natural in real field usage.\n"
            "Rules:\n"
            "- Keep product codes, part numbers, units, and safety wording accurate.\n"
            "- Preserve original meaning exactly.\n"
            "- Do not add extra explanations.\n"
            "- Return strict JSON only.\n"
            "- Output format: {\"translations\": [\"...\", \"...\"]}\n"
            "- The number and order must match the input."
        )
        user_prompt = "Refine these draft translations:\n" + json.dumps(
            review_pairs,
            ensure_ascii=False,
        )

        return self._request_translations(
            system_prompt=system_prompt,
            user_prompt=user_prompt,
            expected_count=len(original_texts),
            model=self.review_model,
            context="openai_refine",
        )

    def batch_translate(
        self,
        texts: List[str],
        target_language: str,
        source_language: str = "en",
        batch_size: int = 40,
    ) -> List[str]:
        """Translate in batches."""
        all_results: List[str] = []

        for index in range(0, len(texts), batch_size):
            batch = texts[index:index + batch_size]
            logger.debug(
                "OpenAI batch translate: %s-%s/%s",
                index + 1,
                min(index + batch_size, len(texts)),
                len(texts),
            )
            all_results.extend(self.translate(batch, target_language, source_language))

        return all_results

    def batch_refine_translations(
        self,
        original_texts: List[str],
        draft_translations: List[str],
        target_language: str,
        source_language: str = "en",
        batch_size: int = 30,
    ) -> List[str]:
        """Refine in batches."""
        all_results: List[str] = []

        for index in range(0, len(original_texts), batch_size):
            source_batch = original_texts[index:index + batch_size]
            draft_batch = draft_translations[index:index + batch_size]
            logger.debug(
                "OpenAI batch refine: %s-%s/%s",
                index + 1,
                min(index + batch_size, len(original_texts)),
                len(original_texts),
            )
            all_results.extend(
                self.refine_translations(
                    source_batch,
                    draft_batch,
                    target_language,
                    source_language=source_language,
                )
            )

        return all_results
