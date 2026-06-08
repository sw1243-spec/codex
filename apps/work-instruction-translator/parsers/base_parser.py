"""파일 파서 기본 클래스"""
from abc import ABC, abstractmethod
from typing import List
from models.file_item import TextSegment
from utils.logger import get_logger

logger = get_logger(__name__)


class BaseParser(ABC):
    """파일 형식별 파서의 기본 추상 클래스"""

    def __init__(self, file_path: str):
        """초기화

        Args:
            file_path: 처리할 파일의 경로
        """
        self.file_path = file_path

    @abstractmethod
    def extract(self) -> List[TextSegment]:
        """파일에서 텍스트 추출

        Returns:
            List[TextSegment]: 추출된 텍스트 세그먼트 리스트
        """
        pass

    @abstractmethod
    def insert(self, segments: List[TextSegment]) -> bool:
        """번역된 텍스트를 파일에 삽입

        Args:
            segments: 번역된 텍스트를 포함한 세그먼트 리스트

        Returns:
            bool: 성공 여부
        """
        pass

    def save(self, output_path: str) -> bool:
        """파일을 다른 경로에 저장

        Args:
            output_path: 저장할 경로

        Returns:
            bool: 성공 여부
        """
        # 구체적인 파서에서 구현
        raise NotImplementedError
