"""폴더 스캔 및 파일 분류 유틸리티"""
from pathlib import Path
from typing import List, Tuple
from models.file_item import FileItem, FileFormat
from .logger import get_logger

logger = get_logger(__name__)


class FileScanner:
    """파일 시스템 스캔 및 파일 분류"""

    # 지원하는 파일 확장자
    SUPPORTED_EXTENSIONS = {
        ".doc": FileFormat.DOCX,
        ".docm": FileFormat.DOCX,
        ".docx": FileFormat.DOCX,
        ".ppt": FileFormat.PPTX,
        ".pptm": FileFormat.PPTX,
        ".pptx": FileFormat.PPTX,
        ".xls": FileFormat.XLSX,
        ".xlsb": FileFormat.XLSX,
        ".csv": FileFormat.XLSX,
        ".xlsx": FileFormat.XLSX,
        ".xlsm": FileFormat.XLSX,
        ".pdf": FileFormat.PDF,
    }
    # 사용자가 자주 넣지만 현재 변환 파이프라인이 직접 지원하지 않는 확장자
    TRACKED_UNSUPPORTED_EXTENSIONS = {
        ".txt",
        ".rtf",
        ".odt",
        ".ods",
        ".odp",
    }

    @staticmethod
    def scan_folder(folder_path: str) -> List[FileItem]:
        """폴더를 스캔하여 지원하는 파일 목록 반환

        Args:
            folder_path: 스캔할 폴더 경로

        Returns:
            List[FileItem]: 발견된 파일 항목 리스트
        """
        folder = Path(folder_path)

        if not folder.exists() or not folder.is_dir():
            logger.error(f"폴더가 존재하지 않습니다: {folder_path}")
            return []

        file_items, _ = FileScanner.scan_folder_with_report(folder_path)
        return file_items

    @staticmethod
    def scan_folder_with_report(folder_path: str) -> Tuple[List[FileItem], List[str]]:
        """폴더를 스캔하고 (지원 파일, 추적된 미지원 파일) 목록 반환

        Args:
            folder_path: 스캔할 폴더 경로

        Returns:
            Tuple[List[FileItem], List[str]]:
                - 지원되는 파일 항목 리스트
                - 추적된 미지원 파일 절대 경로 리스트
        """
        folder = Path(folder_path)

        if not folder.exists() or not folder.is_dir():
            logger.error(f"폴더가 존재하지 않습니다: {folder_path}")
            return [], []

        file_items: List[FileItem] = []
        unsupported_files: List[str] = []

        # 재귀적으로 모든 파일 검색
        for file_path in folder.rglob("*"):
            if not file_path.is_file():
                continue

            ext = file_path.suffix.lower()
            if ext in FileScanner.SUPPORTED_EXTENSIONS:
                file_format = FileScanner.SUPPORTED_EXTENSIONS[ext]
                file_item = FileItem(
                    path=str(file_path),
                    filename=file_path.name,
                    format=file_format,
                )
                file_items.append(file_item)
                logger.debug(f"파일 발견: {file_path.name} ({file_format.value})")
            elif ext in FileScanner.TRACKED_UNSUPPORTED_EXTENSIONS:
                unsupported_files.append(str(file_path))

        logger.info(
            "폴더 스캔 완료: 지원=%d, 미지원(추적)=%d",
            len(file_items),
            len(unsupported_files),
        )
        return file_items, unsupported_files

    @staticmethod
    def get_relative_path(file_path: str, base_folder: str) -> str:
        """파일의 상대 경로 반환

        Args:
            file_path: 파일의 절대 경로
            base_folder: 기준 폴더

        Returns:
            str: 상대 경로
        """
        return str(Path(file_path).relative_to(base_folder))
