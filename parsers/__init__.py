"""항공사별 PDF 추출기를 config.py 설정에 따라 연결합니다."""
from utils.airline_registry import airline_handler


def extract_for(airline, data, category='FM'):
    parser = airline_handler(airline, 'parser')
    return parser(data, category)
