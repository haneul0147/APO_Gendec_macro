"""항공사별 추출기가 공통으로 사용하는 결과 구조와 날짜/파일명 도구."""
import re
from datetime import date, datetime
from dataclasses import dataclass, field
import pandas as pd

DATE_SPACE = r'[^\S\r\n]*'
DATE_PART = rf'[0-9](?:{DATE_SPACE}[0-9])?'
DATE_YEAR = rf'[0-9](?:{DATE_SPACE}[0-9]){{3}}'
DATE = rf'{DATE_PART}{DATE_SPACE}/{DATE_SPACE}{DATE_PART}{DATE_SPACE}/{DATE_SPACE}{DATE_YEAR}'


# 빈 값(NaN)을 빈 문자열로 바꾸고 양쪽 공백을 정리합니다.
def clean(value):
    return '' if pd.isna(value) else str(value).strip()


@dataclass
class Extraction:
    df: pd.DataFrame
    names: list = field(default_factory=list)
    candidates: int = 0
    unresolved: list = field(default_factory=list)
    blockers: list = field(default_factory=list)
    flight: str = ''
    route: tuple = ('','')
    flight_date: date | None = None


# GD 본문 Date 항목을 날짜 객체로 변환합니다. 파일명 날짜를 사용하지 않습니다.
def extract_flight_date(text):
    """Read the flight date on the GD, not the PDF file name."""
    m = re.search(r'\bDate\s*:?\s*([A-Za-z]{3,9}/\d{1,2}/\d{2,4}|\d{1,2}/\d{1,2}/\d{4}|\d{4}[-/.]\d{1,2}[-/.]\d{1,2})\b', text, re.I)
    if not m:
        return None
    for fmt in ('%b/%d/%y','%b/%d/%Y','%B/%d/%y','%B/%d/%Y','%m/%d/%Y','%Y-%m-%d','%Y/%m/%d','%Y.%m.%d'):
        try:
            return datetime.strptime(m.group(1), fmt).date()
        except ValueError:
            continue
    return None


# 운항일_편명_출발지-도착지.xlsx 형식으로 안전한 파일명을 구성합니다.
def output_filename(result):
    flight = re.sub('[^A-Z0-9]', '', result.flight.upper())
    if not flight or not all(re.fullmatch('[A-Z]{3}', code) for code in result.route):
        raise ValueError('편명 또는 운항 구간 누락')
    if result.flight_date is None:
        raise ValueError('GD 운항일 누락')
    return f'{result.flight_date:%Y%m%d}_{flight}_{result.route[0]}-{result.route[1]}.xlsx'


# 날짜로 식별된 문자열에서만 공백을 제거한 뒤 실제 달력 날짜를 검사합니다.
# 존재하지 않는 날짜는 자동 추정하지 않고 ValueError로 보정 대상에 남깁니다.
def parse_crew_date(raw):
    if not re.fullmatch(DATE, raw.strip()):
        raise ValueError('GD 날짜 형식 오류')
    compact = re.sub(r'\s+', '', raw)
    return datetime.strptime(compact, '%m/%d/%Y').strftime('%Y.%m.%d')
