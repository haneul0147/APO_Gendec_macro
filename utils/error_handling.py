"""UI 오류 분류 및 개인정보를 포함하지 않는 최소 진단 로그."""
import logging
from pathlib import Path
from traceback import extract_tb
from pdfminer.pdfdocument import PDFEncryptionError
from pdfminer.pdfparser import PDFSyntaxError
from utils.airline_registry import AirlineConfigError
from utils.data_loader import CodeListError

LOGGER = logging.getLogger(__name__)

# 사용자 메시지는 예외 원문 대신 고정 문구로 표시합니다.
PDF_ERRORS = {
    'password': '암호화되었거나 접근이 제한된 PDF입니다. 승인된 원본 PDF를 확인하세요.',
    'syntax': 'PDF 구조를 읽을 수 없습니다. 손상 여부와 파일 형식을 확인하세요.',
    'io': 'PDF 읽기 중 파일 접근 오류가 발생했습니다. 원본을 다시 업로드하세요.',
    'config': '항공사 함수 연결 설정 오류입니다. 관리자에게 문의하세요.',
    'codes': 'APIS 참조 코드 목록 오류입니다. data 폴더를 확인하세요.',
    'dependency': '필요한 라이브러리를 불러올 수 없습니다. requirements.txt를 확인하세요.',
    'internal': 'PDF 처리 중 내부 오류가 발생했습니다. 재시도하거나 관리자에게 문의하세요.',
}


def report_unexpected(stage, exc):
    """예외의 상세 문자열, 소스 줄, 승무원 데이터 없이 오류 종류/위치만 기록."""
    frames = extract_tb(exc.__traceback__) if exc.__traceback__ else []
    frame = frames[-1] if frames else None
    location = f'{Path(frame.filename).name}:{frame.lineno}' if frame else 'unknown'
    LOGGER.warning('APIS stage=%s error=%s location=%s', stage, type(exc).__name__, location)


def classify_pdf_error(exc):
    """구체적인 예외부터 분류합니다. ValueError 전체를 PDF 손상으로 간주하지 않습니다."""
    if isinstance(exc, AirlineConfigError):
        return 'config'
    if isinstance(exc, CodeListError):
        return 'codes'
    if isinstance(exc, PDFEncryptionError):
        return 'password'
    if isinstance(exc, PDFSyntaxError):
        return 'syntax'
    if isinstance(exc, OSError):
        return 'io'
    if isinstance(exc, ImportError):
        return 'dependency'
    report_unexpected('pdf_extract', exc)
    return 'internal'


def show_error(st, code):
    st.error(PDF_ERRORS.get(code, PDF_ERRORS['internal']))
