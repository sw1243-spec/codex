"""WorkInstruction Translator - 메인 진입점"""
import os
import sys
import threading
from pathlib import Path

# Windows + Python 3.12 환경에서 _tkinter 가 TCL_LIBRARY 를 잘못 설정해
# init.tcl 로딩에 실패하는 사례를 방지한다.
if sys.platform == "win32":
    os.environ.setdefault("TCL_LIBRARY", ".")
    try:
        import ctypes

        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "portfolio.workinstruction.translator"
        )
    except Exception:
        pass

from ui.main_window import MainWindow
from core import HybridTranslator, BatchProcessor, Glossary
from models.file_item import FileItem, TargetLanguage, TranslationProvider
from utils.file_scanner import FileScanner
from utils.logger import get_logger

logger = get_logger(__name__)


class Application:
    """애플리케이션 컨트롤러"""

    PROVIDER_LABELS = {
        "hybrid": "Hybrid",
        "deepl": "DeepL",
        "google": "Google",
        "openai": "OpenAI",
    }
    PROVIDER_REQUIRED_KEYS = {
        "deepl": "deepl_key",
        "google": "google_key",
        "openai": "openai_key",
    }

    UI_TEXT = {
        "en": {
            "missing_provider_key": "❌ {provider} API key is required",
            "missing_hybrid_key": "❌ Hybrid mode requires both DeepL API key (draft) and OpenAI API key (GPT-4o mini review)",
            "missing_claude_key": "❌ Claude API key is required when review is enabled",
            "translation_start": "⏳ Translation started...",
            "scan_summary": "📂 Scan result: supported={supported}, unsupported={unsupported}",
            "unsupported_skipped": "⚠️ Skipped unsupported files ({count}): {files}",
            "stop_requested": "🛑 Stop requested... finishing current tasks safely",
            "cancelled": "🛑 Translation cancelled",
            "already_running": "⚠️ Translation is already running",
            "no_files": "❌ No files to translate",
            "no_languages": "❌ Please select at least one target language",
            "translation_done": "✅ Translation finished: success={success}, failure={failure}",
            "failure_reason_title": "⚠️ Failure reasons (top {count}):",
            "failure_reason_item": "- {reason} (count={count}, example={example})",
            "error": "❌ Error: {error}",
            "keys_cleared": "🔐 API keys cleared from memory",
        },
        "es": {
            "missing_provider_key": "❌ Se requiere la API key de {provider}",
            "missing_hybrid_key": "❌ El modo híbrido requiere DeepL API key (borrador) y OpenAI API key (revisión GPT-4o mini)",
            "missing_claude_key": "❌ Se requiere la API key de Claude cuando la revisión está activada",
            "translation_start": "⏳ Traducción iniciada...",
            "scan_summary": "📂 Resultado de escaneo: compatibles={supported}, no compatibles={unsupported}",
            "unsupported_skipped": "⚠️ Archivos no compatibles omitidos ({count}): {files}",
            "stop_requested": "🛑 Parada solicitada... finalizando tareas actuales con seguridad",
            "cancelled": "🛑 Traducción cancelada",
            "already_running": "⚠️ La traducción ya está en ejecución",
            "no_files": "❌ No hay archivos para traducir",
            "no_languages": "❌ Selecciona al menos un idioma de destino",
            "translation_done": "✅ Traducción finalizada: éxito={success}, fallo={failure}",
            "failure_reason_title": "⚠️ Motivos de fallo (top {count}):",
            "failure_reason_item": "- {reason} (cantidad={count}, ejemplo={example})",
            "error": "❌ Error: {error}",
            "keys_cleared": "🔐 API keys borradas de la memoria",
        },
    }

    STATUS_TEXT = {
        "대기": {"en": "Pending", "es": "Pendiente"},
        "추출 중": {"en": "Extracting", "es": "Extrayendo"},
        "번역 중": {"en": "Translating", "es": "Traduciendo"},
        "삽입 중": {"en": "Inserting", "es": "Insertando"},
        "완료": {"en": "Done", "es": "Completado"},
        "오류": {"en": "Error", "es": "Error"},
    }
    PROGRESS_STAGE_TEXT = {
        "started": {"en": "Preparing tasks", "es": "Preparando tareas"},
        "running": {"en": "Processing", "es": "Procesando"},
        "cancelling": {"en": "Cancelling", "es": "Cancelando"},
        "cancelled": {"en": "Cancelled", "es": "Cancelado"},
        "done": {"en": "Completed", "es": "Completado"},
    }

    def __init__(
        self,
        show_start_overlay: bool = True,
        initial_theme_mode: str = "dark",
    ):
        """초기화"""
        self.window = MainWindow(
            show_start_overlay=show_start_overlay,
            initial_theme_mode=initial_theme_mode,
        )
        self.batch_processor: BatchProcessor | None = None
        self.translator: HybridTranslator | None = None
        self.current_ui_language = "en"
        self._worker_thread: threading.Thread | None = None
        self._is_running = False
        self._stop_requested = False

        # 이벤트 핸들러 연결
        self.window.on_translate_start = self._on_translate_start
        self.window.on_translate_stop = self._on_translate_stop

    def _t(self, key: str, **kwargs) -> str:
        """현재 UI 언어 기준 문자열 반환"""
        language_pack = self.UI_TEXT.get(self.current_ui_language, self.UI_TEXT["en"])
        template = language_pack.get(key, key)
        return template.format(**kwargs)

    def _on_translate_start(self) -> None:
        """번역 시작 이벤트"""
        if self._is_running:
            self.window.add_log(self._t("already_running"))
            return

        config = self.window.get_config()
        self.current_ui_language = config.get("ui_language", "en")
        provider = config["translation_provider"]

        # 번역 시작 직전에 폴더를 다시 스캔해 최신 파일 상태를 반영
        files, unsupported_files = FileScanner.scan_folder_with_report(config["input_folder"])
        self.window.files = files
        self.window.add_log(
            self._t(
                "scan_summary",
                supported=len(files),
                unsupported=len(unsupported_files),
            )
        )
        if unsupported_files:
            preview_names = [Path(file_path).name for file_path in unsupported_files[:3]]
            preview = ", ".join(preview_names)
            if len(unsupported_files) > 3:
                preview += ", ..."
            self.window.add_log(
                self._t(
                    "unsupported_skipped",
                    count=len(unsupported_files),
                    files=preview,
                )
            )

        # 제공자 API 키 유효성 검사
        if provider == "hybrid":
            has_required_hybrid_keys = bool(
                config.get("deepl_key") and config.get("openai_key")
            )
            if not has_required_hybrid_keys:
                self.window.add_log(self._t("missing_hybrid_key"))
                self.window.finish_translation()
                return
        else:
            required_key = self.PROVIDER_REQUIRED_KEYS.get(provider)
            if not required_key or not config.get(required_key):
                provider_label = self.PROVIDER_LABELS.get(provider, provider.upper())
                self.window.add_log(self._t("missing_provider_key", provider=provider_label))
                self.window.finish_translation()
                return

        # Claude 리뷰 사용 시에만 Claude 키 확인
        if config.get("use_claude_review") and not config.get("claude_key"):
            self.window.add_log(self._t("missing_claude_key"))
            self.window.finish_translation()
            return

        files = self.window.files
        target_languages = self.window.get_selected_languages()

        if not files:
            self.window.add_log(self._t("no_files"))
            self.window.finish_translation()
            return

        if not target_languages:
            self.window.add_log(self._t("no_languages"))
            self.window.finish_translation()
            return

        self._is_running = True
        self._stop_requested = False
        self.window.add_log(self._t("translation_start"))
        self._worker_thread = threading.Thread(
            target=self._run_translation_job,
            args=(config, files, target_languages),
            daemon=True,
        )
        self._worker_thread.start()

    def _run_translation_job(
        self,
        config: dict,
        files: list[FileItem],
        target_languages: list[TargetLanguage],
    ) -> None:
        """백그라운드 번역 작업"""
        try:
            glossary = Glossary()
            translation_provider = TranslationProvider(config["translation_provider"])
            self.translator = HybridTranslator(
                translation_provider=translation_provider,
                google_api_key=config["google_key"],
                deepl_api_key=config["deepl_key"],
                openai_api_key=config["openai_key"],
                claude_api_key=config["claude_key"],
                glossary=glossary,
                enable_claude_review=config["use_claude_review"],
                enable_auto_fallback=True,
            )

            self.batch_processor = BatchProcessor(self.translator, max_workers=4)
            self.batch_processor.set_progress_callback(self._on_file_progress)
            self.batch_processor.set_overall_progress_callback(self._on_overall_progress)
            if self._stop_requested:
                self.batch_processor.request_stop()

            success, failure = self.batch_processor.process_files(
                files,
                config["output_folder"],
                target_languages
            )

            if self._stop_requested:
                self.window.add_log(self._t("cancelled"))
            else:
                self.window.add_log(
                    self._t("translation_done", success=success, failure=failure)
                )
                if failure > 0:
                    failure_summary = self.batch_processor.get_failure_reason_summary(top_n=5)
                    if failure_summary:
                        self.window.add_log(
                            self._t(
                                "failure_reason_title",
                                count=len(failure_summary),
                            )
                        )
                        for item in failure_summary:
                            self.window.add_log(
                                self._t(
                                    "failure_reason_item",
                                    reason=item["reason"],
                                    count=item["count"],
                                    example=item["example"],
                                )
                            )

        except Exception as e:
            logger.error(f"번역 중 오류: {e}")
            self.window.add_log(self._t("error", error=e))
        finally:
            self.window.run_on_ui_thread(self._finish_after_worker)

    def _finish_after_worker(self) -> None:
        """작업 종료 후 UI 정리"""
        self._is_running = False
        self.window.finish_translation()
        self.window.clear_api_keys()
        self.window.add_log(self._t("keys_cleared"))
        self.batch_processor = None
        self.translator = None

    def _on_translate_stop(self) -> None:
        """번역 중지 이벤트"""
        if not self._is_running:
            self.window.finish_translation()
            return

        self._stop_requested = True
        if self.batch_processor:
            self.batch_processor.request_stop()
        self.window.add_log(self._t("stop_requested"))

    def _on_file_progress(
        self,
        file_item: FileItem,
        target_language: TargetLanguage,
        message: str
    ) -> None:
        """파일 처리 진행 콜백

        Args:
            file_item: 처리 중인 파일
            target_language: 처리 언어
            message: 상태 메시지
        """
        localized_message = self.STATUS_TEXT.get(message, {}).get(
            self.current_ui_language,
            message
        )
        log_msg = f"[{file_item.filename} | {target_language.value}] {localized_message}"
        self.window.add_log(log_msg)
        logger.debug(log_msg)

    def _on_overall_progress(self, completed: int, total: int, stage: str) -> None:
        """전체 진행률 콜백"""
        stage_text = self.PROGRESS_STAGE_TEXT.get(stage, {}).get(
            self.current_ui_language,
            stage
        )
        self.window.update_progress(completed, total, stage_text)

    def run(self) -> None:
        """애플리케이션 실행"""
        logger.info("WorkInstruction Translator 시작")
        self.window.mainloop()


def _launch_startup_welcome() -> tuple[bool, bool, str]:
    """Launch web startup screen.

    Returns:
        tuple[should_continue, show_tk_overlay, initial_theme_mode]
    """
    project_root = Path(__file__).resolve().parent
    welcome_index = project_root / "frontend_preview" / "dist" / "index.html"

    if not welcome_index.exists():
        logger.warning("Web welcome build not found: %s", welcome_index)
        return True, True, "dark"

    try:
        from ui.welcome_webview_translator import show_welcome_webview
    except Exception as exc:  # noqa: BLE001
        logger.warning("Web welcome module unavailable, falling back to Tk overlay: %s", exc)
        return True, True, "dark"

    try:
        accepted, selected_theme_mode = show_welcome_webview(welcome_index)
        if not accepted:
            return False, False, selected_theme_mode
        return True, False, selected_theme_mode
    except Exception as exc:  # noqa: BLE001
        logger.warning("Web welcome launch failed, falling back to Tk overlay: %s", exc)
        return True, True, "dark"


if __name__ == "__main__":
    should_continue, show_tk_overlay, initial_theme_mode = _launch_startup_welcome()
    if not should_continue:
        sys.exit(0)

    app = Application(
        show_start_overlay=show_tk_overlay,
        initial_theme_mode=initial_theme_mode,
    )
    app.run()
