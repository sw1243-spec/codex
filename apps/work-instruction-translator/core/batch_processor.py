"""일괄 처리 오케스트레이터"""
from pathlib import Path
from typing import List, Callable
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
from concurrent.futures import CancelledError
from models.file_item import FileItem, TranslationStatus, TargetLanguage
from parsers import BaseParser, DocxParser, PptxParser, XlsxParser, PdfParser
from .translator import HybridTranslator
from utils.logger import get_logger
from utils.legacy_converter import LegacyConverter, LegacyConversionError

logger = get_logger(__name__)


class BatchProcessor:
    """일괄 파일 처리 및 진행률 관리"""

    def __init__(
        self,
        translator: HybridTranslator,
        max_workers: int = 4
    ):
        """초기화

        Args:
            translator: 번역 엔진
            max_workers: 동시 처리 스레드 수
        """
        self.translator = translator
        self.max_workers = max_workers
        self.progress_callback: Callable[[FileItem, TargetLanguage, str], None] | None = None
        self.overall_progress_callback: Callable[[int, int, str], None] | None = None
        self._stop_event = threading.Event()
        self.failure_details: list[dict[str, str]] = []

    def set_progress_callback(
        self,
        callback: Callable[[FileItem, TargetLanguage, str], None]
    ) -> None:
        """진행률 콜백 설정

        Args:
            callback: (FileItem, TargetLanguage, message) → None 형태의 콜백 함수
        """
        self.progress_callback = callback

    def set_overall_progress_callback(
        self,
        callback: Callable[[int, int, str], None]
    ) -> None:
        """전체 진행률 콜백 설정

        Args:
            callback: (completed, total, stage) → None 형태의 콜백 함수
        """
        self.overall_progress_callback = callback

    def request_stop(self) -> None:
        """처리 중지 요청"""
        self._stop_event.set()

    def clear_stop(self) -> None:
        """중지 요청 초기화"""
        self._stop_event.clear()

    def is_stop_requested(self) -> bool:
        """중지 요청 여부 반환"""
        return self._stop_event.is_set()

    def process_files(
        self,
        file_items: List[FileItem],
        output_folder: str,
        target_languages: List[TargetLanguage]
    ) -> tuple[int, int]:  # (성공, 실패)
        """일괄 파일 처리

        Args:
            file_items: 처리할 파일 목록
            output_folder: 출력 폴더 경로
            target_languages: 번역할 언어 리스트

        Returns:
            tuple[int, int]: (성공 수, 실패 수)
        """
        logger.info(f"일괄 처리 시작: {len(file_items)}개 파일, {target_languages}")

        success_count = 0
        failure_count = 0
        total_tasks = 0
        completed_tasks = 0
        self.failure_details = []

        # 스레드 풀을 사용한 병렬 처리
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {}
            cancellation_sent = False

            # 각 파일과 언어별로 처리 작업 제출
            for file_item in file_items:
                if self.is_stop_requested():
                    break

                if not file_item.selected:
                    continue

                for target_lang in target_languages:
                    if self.is_stop_requested():
                        break

                    future = executor.submit(
                        self._process_single_file,
                        file_item,
                        output_folder,
                        target_lang
                    )
                    futures[future] = (file_item, target_lang)

            total_tasks = len(futures)
            self._update_overall_progress(0, total_tasks, "started")

            # 완료된 작업 처리
            for future in as_completed(futures):
                if self.is_stop_requested() and not cancellation_sent:
                    # 아직 시작되지 않은 작업은 취소 시도
                    for pending in futures:
                        if not pending.done():
                            pending.cancel()
                    cancellation_sent = True

                file_item, target_lang = futures[future]
                try:
                    result = future.result()
                    if isinstance(result, tuple):
                        task_success, task_error = result
                    else:
                        task_success, task_error = bool(result), None

                    if task_success:
                        success_count += 1
                    else:
                        if not self.is_stop_requested():
                            failure_count += 1
                            self._record_failure_detail(
                                file_item,
                                target_lang,
                                task_error or file_item.error_message or "unknown error",
                            )
                except CancelledError:
                    logger.debug(f"작업 취소됨: {file_item.filename} → {target_lang.name}")
                except Exception as e:
                    logger.error(f"처리 중 예외 발생: {e}")
                    if not self.is_stop_requested():
                        failure_count += 1
                        self._record_failure_detail(
                            file_item,
                            target_lang,
                            f"unhandled exception: {e}",
                        )

                completed_tasks += 1
                progress_stage = "cancelling" if self.is_stop_requested() else "running"
                self._update_overall_progress(completed_tasks, total_tasks, progress_stage)

        final_stage = "cancelled" if self.is_stop_requested() else "done"
        self._update_overall_progress(completed_tasks, total_tasks, final_stage)
        logger.info(f"일괄 처리 완료: 성공={success_count}, 실패={failure_count}")
        return success_count, failure_count

    def _record_failure_detail(
        self,
        file_item: FileItem,
        target_language: TargetLanguage,
        reason: str | None,
    ) -> None:
        """Record a failure item so UI can summarize concrete reasons."""
        self.failure_details.append(
            {
                "file": file_item.filename,
                "language": target_language.value,
                "reason": self._normalize_failure_reason(reason),
            }
        )

    @staticmethod
    def _normalize_failure_reason(reason: str | None) -> str:
        """Normalize noisy prefixes so repeated failures can be grouped."""
        if not reason:
            return "unknown error"

        normalized = " ".join(str(reason).split())
        for prefix in (
            "파일 처리 실패:",
            "File processing failed:",
            "legacy format conversion failed:",
        ):
            if normalized.startswith(prefix):
                normalized = normalized[len(prefix):].strip()
        return normalized or "unknown error"

    def get_failure_reason_summary(self, top_n: int = 5) -> list[dict[str, str | int]]:
        """Return grouped failure reason summary with count and one example."""
        grouped: dict[str, dict[str, str | int]] = {}

        for item in self.failure_details:
            reason = item["reason"]
            entry = grouped.get(reason)
            if entry is None:
                entry = {
                    "reason": reason,
                    "count": 0,
                    "example": f"{item['file']} | {item['language']}",
                }
                grouped[reason] = entry
            entry["count"] = int(entry["count"]) + 1

        ordered = sorted(
            grouped.values(),
            key=lambda row: int(row["count"]),
            reverse=True,
        )
        return ordered[:top_n]

    def _process_single_file(
        self,
        file_item: FileItem,
        output_folder: str,
        target_language: TargetLanguage
    ) -> tuple[bool, str | None]:
        """단일 파일 처리

        Args:
            file_item: 처리할 파일
            output_folder: 출력 폴더
            target_language: 목표 언어

        Returns:
            tuple[bool, str | None]: (성공 여부, 실패 이유)
        """
        prepared_path = file_item.path
        preferred_output_ext: str | None = None
        temp_dir: str | None = None

        try:
            if self.is_stop_requested():
                return False, "stop requested"

            file_item.error_message = None

            prepared_path, preferred_output_ext, temp_dir = self._prepare_input_file(file_item)

            self._update_status(file_item, target_language, TranslationStatus.EXTRACTING)

            # 파서 선택
            parser = self._get_parser(file_item, prepared_path)
            if not parser:
                raise ValueError(f"지원하지 않는 형식: {file_item.format}")

            # 텍스트 추출
            segments = parser.extract()
            if not segments:
                if file_item.format.value == "pdf":
                    error_msg = "no extractable text; PDF parser is not implemented yet"
                else:
                    error_msg = "no extractable text found"
                logger.warning(f"추출된 텍스트가 없습니다: {file_item.filename}")
                file_item.error_message = error_msg
                self._update_status(file_item, target_language, TranslationStatus.ERROR)
                return False, error_msg

            if self.is_stop_requested():
                return False, "stop requested"

            self._update_status(file_item, target_language, TranslationStatus.TRANSLATING)

            # 번역
            translated_segments = self.translator.translate_segments(
                segments,
                target_language
            )

            if self.is_stop_requested():
                return False, "stop requested"

            self._update_status(file_item, target_language, TranslationStatus.INSERTING)

            # 번역 텍스트 삽입
            success = parser.insert(translated_segments)
            if not success:
                raise Exception("텍스트 삽입 실패")

            # 출력 경로 생성
            output_path = self._get_output_path(
                file_item,
                output_folder,
                target_language,
                preferred_output_ext,
            )

            if self.is_stop_requested():
                return False, "stop requested"

            # 파일 저장
            success = parser.save(output_path)
            if not success:
                raise Exception("파일 저장 실패")

            self._update_status(file_item, target_language, TranslationStatus.DONE)
            logger.info(f"파일 처리 완료: {file_item.filename} → {target_language.name}")
            return True, None

        except LegacyConversionError as e:
            error_msg = f"legacy format conversion failed: {e}"
            logger.error(error_msg)
            file_item.error_message = error_msg
            self._update_status(file_item, target_language, TranslationStatus.ERROR)
            return False, error_msg
        except Exception as e:
            error_msg = f"파일 처리 실패: {e}"
            logger.error(error_msg)
            file_item.error_message = error_msg
            self._update_status(file_item, target_language, TranslationStatus.ERROR)
            return False, error_msg
        finally:
            LegacyConverter.cleanup_temp_dir(temp_dir)

    def _prepare_input_file(
        self,
        file_item: FileItem,
    ) -> tuple[str, str | None, str | None]:
        """Converts legacy file inputs into parser-friendly formats when needed."""
        original_ext = Path(file_item.path).suffix.lower()
        if original_ext in {".xls", ".xlsb", ".csv", ".doc", ".ppt"}:
            converted_path, output_ext, temp_dir = LegacyConverter.prepare_for_parser(file_item.path)
            logger.info(
                "legacy input converted: %s -> %s",
                file_item.path,
                converted_path,
            )
            return converted_path, output_ext, temp_dir
        return file_item.path, None, None

    def _get_parser(self, file_item: FileItem, parser_input_path: str | None = None) -> BaseParser | None:
        """파일 형식에 맞는 파서 반환

        Args:
            file_item: 파일 항목
            parser_input_path: parser에 전달할 실제 경로 (legacy 변환 경로 포함)

        Returns:
            BaseParser | None: 적절한 파서 또는 None
        """
        parser_map = {
            "docx": DocxParser,
            "pptx": PptxParser,
            "xlsx": XlsxParser,
            "pdf": PdfParser,
        }

        parser_class = parser_map.get(file_item.format.value)
        if parser_class:
            parser_path = parser_input_path or file_item.path
            return parser_class(parser_path)

        return None

    def _get_output_path(
        self,
        file_item: FileItem,
        output_folder: str,
        target_language: TargetLanguage,
        preferred_ext: str | None = None,
    ) -> str:
        """출력 파일 경로 생성

        Args:
            file_item: 파일 항목
            output_folder: 기본 출력 폴더
            target_language: 목표 언어

        Returns:
            str: 완전한 출력 경로
        """
        lang_folder_map = {
            TargetLanguage.BENGALI: "bengali",
            TargetLanguage.SPANISH: "spanish",
            TargetLanguage.WOLOF: "wolof",
            TargetLanguage.FRENCH: "french",
            TargetLanguage.KOREAN: "korean",
        }
        lang_folder = lang_folder_map.get(target_language, target_language.name.lower())
        output_dir = Path(output_folder) / lang_folder
        output_dir.mkdir(parents=True, exist_ok=True)

        output_filename = self._get_output_filename(file_item, preferred_ext)
        output_path = output_dir / output_filename
        return str(output_path)

    @staticmethod
    def _get_output_filename(file_item: FileItem, preferred_ext: str | None) -> str:
        """Build output filename while preventing invalid legacy extension output."""
        original_path = Path(file_item.filename)
        original_ext = original_path.suffix.lower()

        if not preferred_ext:
            if original_ext == ".docm":
                preferred_ext = ".docx"
            elif original_ext == ".pptm":
                preferred_ext = ".pptx"

        if not preferred_ext:
            return file_item.filename

        return f"{original_path.stem}{preferred_ext}"

    def _update_status(
        self,
        file_item: FileItem,
        target_language: TargetLanguage,
        status: TranslationStatus
    ) -> None:
        """파일 상태 업데이트

        Args:
            file_item: 파일 항목
            target_language: 목표 언어
            status: 새 상태
        """
        if self.progress_callback:
            self.progress_callback(file_item, target_language, status.value)

    def _update_overall_progress(
        self,
        completed: int,
        total: int,
        stage: str
    ) -> None:
        """전체 진행률 업데이트 콜백 호출

        Args:
            completed: 완료된 작업 수
            total: 전체 작업 수
            stage: started/running/cancelling/cancelled/done
        """
        if self.overall_progress_callback:
            self.overall_progress_callback(completed, total, stage)
