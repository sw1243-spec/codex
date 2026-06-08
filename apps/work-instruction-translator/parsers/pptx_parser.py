"""PPTX 파일 파서"""
from typing import List
from pathlib import Path
import uuid
from pptx import Presentation
from models.file_item import TextSegment
from .base_parser import BaseParser
from utils.logger import get_logger

logger = get_logger(__name__)


class PptxParser(BaseParser):
    """PPTX 파일의 텍스트 추출 및 삽입"""

    def __init__(self, file_path: str):
        """초기화

        Args:
            file_path: PPTX 파일 경로
        """
        super().__init__(file_path)
        self.presentation: Presentation | None = None
        self._load_presentation()

    def _load_presentation(self) -> None:
        """PPTX 프레젠테이션 로드"""
        try:
            self.presentation = Presentation(self.file_path)
            logger.debug(f"PPTX 프레젠테이션 로드 완료: {self.file_path}")
        except Exception as e:
            logger.error(f"PPTX 프레젠테이션 로드 실패: {e}")

    def extract(self) -> List[TextSegment]:
        """PPTX에서 텍스트 추출

        Returns:
            List[TextSegment]: 추출된 텍스트 세그먼트
        """
        if not self.presentation:
            logger.error("프레젠테이션이 로드되지 않았습니다")
            return []

        segments: List[TextSegment] = []

        try:
            # 슬라이드별 텍스트 추출
            for slide_idx, slide in enumerate(self.presentation.slides):
                for shape_idx, shape in enumerate(slide.shapes):
                    if hasattr(shape, "text") and shape.text.strip():
                        segment = TextSegment(
                            id=str(uuid.uuid4()),
                            original_text=shape.text,
                            location={
                                "slide_index": slide_idx,
                                "shape_index": shape_idx
                            }
                        )
                        segments.append(segment)
                        logger.debug(f"슬라이드 {slide_idx} 텍스트 추출: {shape.text[:50]}...")

            logger.info(f"PPTX 텍스트 추출 완료: {len(segments)}개 세그먼트")
            return segments

        except Exception as e:
            logger.error(f"텍스트 추출 중 오류: {e}")
            return []

    def insert(self, segments: List[TextSegment]) -> bool:
        """번역된 텍스트를 PPTX에 삽입

        Args:
            segments: 번역된 텍스트를 포함한 세그먼트

        Returns:
            bool: 성공 여부
        """
        if not self.presentation:
            logger.error("프레젠테이션이 로드되지 않았습니다")
            return False

        try:
            for segment in segments:
                if not segment.location:
                    continue

                slide_idx = segment.location.get("slide_index")
                shape_idx = segment.location.get("shape_index")

                if slide_idx is not None and shape_idx is not None:
                    if slide_idx < len(self.presentation.slides):
                        slide = self.presentation.slides[slide_idx]
                        if shape_idx < len(slide.shapes):
                            shape = slide.shapes[shape_idx]
                            if hasattr(shape, "text_frame"):
                                # 텍스트 프레임 전체 교체
                                text_frame = shape.text_frame
                                text_frame.clear()
                                p = text_frame.paragraphs[0]
                                p.text = segment.translated_text

            logger.info(f"PPTX 텍스트 삽입 완료: {len(segments)}개 세그먼트")
            return True

        except Exception as e:
            logger.error(f"텍스트 삽입 중 오류: {e}")
            return False

    def save(self, output_path: str) -> bool:
        """PPTX 파일 저장

        Args:
            output_path: 저장 경로

        Returns:
            bool: 성공 여부
        """
        if not self.presentation:
            logger.error("저장할 프레젠테이션이 없습니다")
            return False

        try:
            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            self.presentation.save(output_path)
            logger.info(f"PPTX 파일 저장 완료: {output_path}")
            return True
        except Exception as e:
            logger.error(f"PPTX 파일 저장 실패: {e}")
            return False
