"""Hybrid translation engine.

Workflow summary:
- Single-provider modes: selected provider + optional fallback.
- Hybrid mode: DeepL draft first, then GPT-4o mini refinement.
- Optional Claude terminology review can run after that.
"""

from typing import List

from models.file_item import TargetLanguage, TextSegment, TranslationProvider
from utils.claude_client import ClaudeClient
from utils.deepl_client import DeepLClient
from utils.google_client import GoogleTranslateClient
from utils.logger import get_logger
from utils.openai_client import OpenAITranslateClient
from utils.translation_errors import TranslationServiceError

from .glossary import Glossary

logger = get_logger(__name__)


class HybridTranslator:
    """Translation orchestrator with hybrid workflow support."""

    FALLBACK_ORDER = [
        TranslationProvider.DEEPL,
        TranslationProvider.GOOGLE,
        TranslationProvider.OPENAI,
    ]

    HYBRID_DRAFT_ORDER = [
        TranslationProvider.DEEPL,
        TranslationProvider.GOOGLE,
        TranslationProvider.OPENAI,
    ]

    def __init__(
        self,
        translation_provider: TranslationProvider = TranslationProvider.DEEPL,
        google_api_key: str = "",
        deepl_api_key: str = "",
        openai_api_key: str = "",
        claude_api_key: str = "",
        glossary: Glossary | None = None,
        enable_claude_review: bool = False,
        enable_auto_fallback: bool = True,
    ):
        """Initialize translator clients and runtime options."""
        self.translation_provider = translation_provider
        self.enable_claude_review = enable_claude_review
        self.enable_auto_fallback = enable_auto_fallback

        self.google_client = GoogleTranslateClient(google_api_key) if google_api_key else None
        self.deepl_client = DeepLClient(deepl_api_key) if deepl_api_key else None
        self.openai_client = OpenAITranslateClient(openai_api_key) if openai_api_key else None
        self.claude_client = ClaudeClient(claude_api_key) if claude_api_key else None
        self.glossary = glossary or Glossary()

    def _get_translation_client_map(self) -> dict[TranslationProvider, object | None]:
        """Return configured client instances by provider."""
        return {
            TranslationProvider.DEEPL: self.deepl_client,
            TranslationProvider.GOOGLE: self.google_client,
            TranslationProvider.OPENAI: self.openai_client,
        }

    def _get_provider_attempt_order(self, target_language: TargetLanguage) -> list[TranslationProvider]:
        """Return provider attempt order for primary draft translation."""
        _ = target_language  # keep signature explicit for future language-specific policies

        if self.translation_provider == TranslationProvider.HYBRID:
            if self.enable_auto_fallback:
                return list(self.HYBRID_DRAFT_ORDER)
            return [TranslationProvider.DEEPL]

        ordered = [self.translation_provider]
        if self.enable_auto_fallback:
            for provider in self.FALLBACK_ORDER:
                if provider not in ordered:
                    ordered.append(provider)
        return ordered

    def _translate_with_fallback(
        self,
        texts: List[str],
        target_language: TargetLanguage,
    ) -> tuple[List[str], TranslationProvider]:
        """Translate using ordered providers until one succeeds."""
        client_map = self._get_translation_client_map()
        errors: list[str] = []
        provider_attempt_order = self._get_provider_attempt_order(target_language)

        for attempt_index, provider in enumerate(provider_attempt_order):
            client = client_map.get(provider)
            if not client:
                errors.append(f"{provider.value}: client_not_configured")
                continue

            try:
                logger.info("Translation provider attempt: provider=%s", provider.value)
                translated = client.batch_translate(texts, target_language.value)
                if len(translated) != len(texts):
                    raise TranslationServiceError(
                        f"response count mismatch: expected={len(texts)}, got={len(translated)}"
                    )

                if self.translation_provider == TranslationProvider.HYBRID:
                    logger.info(
                        "Hybrid draft provider=%s for target=%s",
                        provider.value,
                        target_language.value,
                    )
                elif attempt_index > 0:
                    logger.warning(
                        "Fallback succeeded: %s -> %s",
                        self.translation_provider.value,
                        provider.value,
                    )

                return translated, provider

            except Exception as error:
                errors.append(f"{provider.value}: {error}")
                logger.warning("Provider failed(provider=%s): %s", provider.value, error)
                if not self.enable_auto_fallback:
                    break

        raise TranslationServiceError("all translation providers failed: " + " | ".join(errors))

    def _apply_openai_hybrid_refinement(
        self,
        segments: List[TextSegment],
        target_language: TargetLanguage,
    ) -> None:
        """Second pass in hybrid mode: refine draft with GPT-4o mini."""
        if not self.openai_client:
            logger.warning(
                "Hybrid refinement skipped: OpenAI key is not configured"
            )
            return

        original_texts = [segment.original_text for segment in segments]
        draft_texts = [segment.translated_text for segment in segments]

        try:
            refined_texts = self.openai_client.batch_refine_translations(
                original_texts,
                draft_texts,
                target_language.value,
            )
            for segment, refined_text in zip(segments, refined_texts):
                segment.translated_text = refined_text

            logger.info(
                "Hybrid refinement completed with OpenAI model=%s",
                self.openai_client.review_model,
            )
        except Exception as error:
            logger.warning(
                "Hybrid refinement failed; keeping draft translation. error=%s",
                error,
            )

    def translate_segments(
        self,
        segments: List[TextSegment],
        target_language: TargetLanguage,
        use_claude_review: bool | None = None,
    ) -> List[TextSegment]:
        """Translate all segments and run optional refinement/review stages."""
        if not segments:
            return []

        if use_claude_review is None:
            use_claude_review = self.enable_claude_review

        logger.info(
            "Translation start: count=%s, target=%s, provider=%s, fallback=%s",
            len(segments),
            target_language.name,
            self.translation_provider.value,
            self.enable_auto_fallback,
        )

        texts = [segment.original_text for segment in segments]
        translated_texts, used_provider = self._translate_with_fallback(texts, target_language)
        logger.info("Primary draft translation done: provider=%s", used_provider.value)

        for segment, translated in zip(segments, translated_texts):
            segment.translated_text = translated

        # Hybrid workflow stage 2: GPT-4o mini review/refinement.
        if self.translation_provider == TranslationProvider.HYBRID:
            self._apply_openai_hybrid_refinement(segments, target_language)

        # Optional stage 3: Claude terminology review.
        if use_claude_review:
            if not self.claude_client:
                logger.warning(
                    "Claude review is enabled but Claude API key is not configured; skipping review"
                )
                return segments

            logger.info("Starting Claude terminology review")
            segments_to_review = self._filter_segments_needing_review(segments)

            if segments_to_review:
                logger.info(
                    "Review candidates: %s/%s segments",
                    len(segments_to_review),
                    len(segments),
                )

                review_data = [
                    {
                        "segment": segment,
                        "original": segment.original_text,
                        "translated": segment.translated_text,
                    }
                    for segment in segments_to_review
                ]

                glossary_entries = self.glossary.get_glossary_for_claude(target_language)
                corrected_texts = self.claude_client.batch_review(
                    review_data,
                    target_language,
                    glossary_entries,
                )

                for review_item, corrected in zip(review_data, corrected_texts):
                    review_item["segment"].translated_text = corrected
            else:
                logger.info("No segments need terminology review")

        logger.info("Translation completed")
        return segments

    def _filter_segments_needing_review(self, segments: List[TextSegment]) -> List[TextSegment]:
        """Return only segments containing glossary terms."""
        filtered: list[TextSegment] = []

        for segment in segments:
            found_terms = self.glossary.find_entries_in_text(segment.original_text)
            if found_terms:
                filtered.append(segment)
                logger.debug(
                    "Review target found: %s",
                    ", ".join(term.english for term in found_terms),
                )

        return filtered
