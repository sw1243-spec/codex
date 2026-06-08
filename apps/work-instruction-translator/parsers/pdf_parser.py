"""PDF 파일 파서"""
from typing import List
from pathlib import Path
import uuid
from models.file_item import TextSegment
from .base_parser import BaseParser
from utils.logger import get_logger

logger = get_logger(__name__)


class PdfParser(BaseParser):
    """PDF 파일의 텍스트 추출 및 삽입

    TODO: PDF는 복잡한 형식이므로 다음 중 하나 선택:
    - 방법 1: PDF → DOCX 변환 (LibreOffice) → python-docx로 처리 → DOCX → PDF 재변환
    - 방법 2: pypdf로 텍스트 추출 → 번역 → reportlab로 새 PDF 생성
    - 방법 3: pypdf로 폼 필드 추출 → 번역 → 폼 필드에 삽입
    """

    def __init__(self, file_path: str):
        """초기화

        Args:
            file_path: PDF 파일 경로
        """
        super().__init__(file_path)
        logger.warning("PDF 파서는 아직 구현 중입니다")

    def extract(self) -> List[TextSegment]:
        """PDF에서 텍스트 추출

        Returns:
            List[TextSegment]: 추출된 텍스트 세그먼트 (아직 미구현)
        """
        logger.warning("PDF 추출 기능이 아직 구현되지 않았습니다")
        # TODO: PDF → DOCX 변환 후 DocxParser 사용 또는 pypdf 직접 처리
        return []

    def insert(self, segments: List[TextSegment]) -> bool:
        """번역된 텍스트를 PDF에 삽입

        Args:
            segments: 번역된 텍스트를 포함한 세그먼트

        Returns:
            bool: 성공 여부 (아직 미구현)
        """
        logger.warning("PDF 삽입 기능이 아직 구현되지 않았습니다")
        # TODO: 구현
        return False

    def save(self, output_path: str) -> bool:
        """PDF 파일 저장

        Args:
            output_path: 저장 경로

        Returns:
            bool: 성공 여부
        """
        logger.warning("PDF 저장 기능이 아직 구현되지 않았습니다")
        return False
