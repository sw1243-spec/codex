"""DOCX 파일 파서"""
from typing import List
from pathlib import Path
import uuid
from docx import Document
from docx.oxml import OxmlElement
from models.file_item import TextSegment
from .base_parser import BaseParser
from utils.logger import get_logger

logger = get_logger(__name__)


class DocxParser(BaseParser):
    """DOCX 파일의 텍스트 추출 및 삽입"""

    def __init__(self, file_path: str):
        """초기화

        Args:
            file_path: DOCX 파일 경로
        """
        super().__init__(file_path)
        self.doc: Document | None = None
        self._load_document()

    def _load_document(self) -> None:
        """DOCX 문서 로드"""
        try:
            self.doc = Document(self.file_path)
            logger.debug(f"DOCX 문서 로드 완료: {self.file_path}")
        except Exception as e:
            logger.error(f"DOCX 문서 로드 실패: {e}")

    def extract(self) -> List[TextSegment]:
        """DOCX에서 텍스트 추출

        Returns:
            List[TextSegment]: 추출된 텍스트 세그먼트
        """
        if not self.doc:
            logger.error("문서가 로드되지 않았습니다")
            return []

        segments: List[TextSegment] = []

        try:
            # 단락(Paragraph) 추출
            for para_idx, paragraph in enumerate(self.doc.paragraphs):
                if paragraph.text.strip():
                    segment = TextSegment(
                        id=str(uuid.uuid4()),
                        original_text=paragraph.text,
                        location={"paragraph_index": para_idx}
                    )
                    segments.append(segment)
                    logger.debug(f"단락 추출: {para_idx} - {paragraph.text[:50]}...")

            # 표(Table) 내 텍스트 추출
            for table_idx, table in enumerate(self.doc.tables):
                for row_idx, row in enumerate(table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        if cell.text.strip():
                            segment = TextSegment(
                                id=str(uuid.uuid4()),
                                original_text=cell.text,
                                location={
                                    "table_index": table_idx,
                                    "row_index": row_idx,
                                    "cell_index": cell_idx
                                }
                            )
                            segments.append(segment)

            logger.info(f"DOCX 텍스트 추출 완료: {len(segments)}개 세그먼트")
            return segments

        except Exception as e:
            logger.error(f"텍스트 추출 중 오류: {e}")
            return []

    def insert(self, segments: List[TextSegment]) -> bool:
        """번역된 텍스트를 DOCX에 삽입

        Args:
            segments: 번역된 텍스트를 포함한 세그먼트

        Returns:
            bool: 성공 여부
        """
        if not self.doc:
            logger.error("문서가 로드되지 않았습니다")
            return False

        try:
            for segment in segments:
                if not segment.location:
                    continue

                # 단락에 삽입
                if "paragraph_index" in segment.location:
                    para_idx = segment.location["paragraph_index"]
                    if para_idx < len(self.doc.paragraphs):
                        paragraph = self.doc.paragraphs[para_idx]
                        # 기존 텍스트 삭제
                        for run in paragraph.runs:
                            run.text = ""
                        # 번역 텍스트 삽입
                        if paragraph.runs:
                            paragraph.runs[0].text = segment.translated_text
                        else:
                            paragraph.add_run(segment.translated_text)

                # 표에 삽입
                elif "table_index" in segment.location:
                    table_idx = segment.location["table_index"]
                    row_idx = segment.location["row_index"]
                    cell_idx = segment.location["cell_index"]

                    if table_idx < len(self.doc.tables):
                        table = self.doc.tables[table_idx]
                        if row_idx < len(table.rows):
                            row = table.rows[row_idx]
                            if cell_idx < len(row.cells):
                                cell = row.cells[cell_idx]
                                # 셀 내용 교체
                                cell.text = segment.translated_text

            logger.info(f"DOCX 텍스트 삽입 완료: {len(segments)}개 세그먼트")
            return True

        except Exception as e:
            logger.error(f"텍스트 삽입 중 오류: {e}")
            return False

    def save(self, output_path: str) -> bool:
        """DOCX 파일 저장

        Args:
            output_path: 저장 경로

        Returns:
            bool: 성공 여부
        """
        if not self.doc:
            logger.error("저장할 문서가 없습니다")
            return False

        try:
            # 출력 폴더 생성
            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            self.doc.save(output_path)
            logger.info(f"DOCX 파일 저장 완료: {output_path}")
            return True
        except Exception as e:
            logger.error(f"DOCX 파일 저장 실패: {e}")
            return False
