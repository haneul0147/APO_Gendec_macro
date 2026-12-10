"""CARGOLUX CV/C8 공통 Gendec 추출기. 실제 두 양식의 텍스트 구조 기준."""
import io
import re
from datetime import date, datetime
import pandas as pd
import pdfplumber
from config import COLS
from parsers.common import Extraction, DATE_PART, DATE_SPACE
from utils.name_parser import cargolux_name_recommendation, strip_pic

# 날짜의 숫자 사이 공백을 허용하되, 이름/여권번호의 공백은 건드리지 않습니다.
YEAR2 = rf'[0-9]{DATE_SPACE}[0-9]'
BIRTH = rf'{DATE_PART}{DATE_SPACE}/{DATE_SPACE}{DATE_PART}{DATE_SPACE}/(?:{YEAR2}{DATE_SPACE}{YEAR2}|{YEAR2})'
# Port, ID, Name, Pax(표본에서는 공란), Pos, Passport, Birth Date, G, Ntly.
# PIC는 Name 끝에 포함될 수 있으므로 이름 분리 단계에서 제거합니다.
ROW = re.compile(rf'^\s*(?:[A-Z]{{3}}\s+)?\d+\s+(?P<name>.+?)\s+'
                 rf'(?P<role>[A-Z]{{1,3}})\s+(?P<passport>[A-Z0-9]+)\s+'
                 rf'(?P<birth>{BIRTH})\s+(?P<gender>[MFUX])\s+(?P<nation>[A-Z]{{3}})(?:\s|$)', re.I)
CANDIDATE = re.compile(r'^\s*(?:[A-Z]{3}\s+)?\d+\s+\S', re.I)
HEADER = re.compile(r'\bPort\s+ID\s+Name\s+Pax\s+Pos\s+Passport\s+Birth\s+Date\s+G\s+Ntly\b', re.I)
FLIGHT = re.compile(r'\bFlight\s*:?\s*((?:CV|C8)\s*\d+[A-Z]?)\b', re.I)


def parse_flight_date(text):
    """운항일은 DD/Mon/YY. PDF 생성일(Generated on)과 구분합니다."""
    m = re.search(r'\bDate\s*:?\s*(\d{1,2}/[A-Za-z]{3,9}/\d{2,4})\b', text, re.I)
    if m:
        for fmt in ('%d/%b/%y', '%d/%b/%Y', '%d/%B/%y', '%d/%B/%Y'):
            try:
                return datetime.strptime(m.group(1), fmt).date()
            except ValueError:
                pass
    return None


def parse_birth_date(raw, flight_date):
    """DD/MM/YY -> YYYY.MM.DD. 2자리 연도는 운항일 기준 가장 최근 해당 연도.
    실제 여권과 대조가 필요하며 존재하지 않는 날짜/미래 생일은 오류 처리합니다.
    """
    if not re.fullmatch(BIRTH, raw.strip()) or flight_date is None:
        raise ValueError('CARGOLUX 날짜 형식 오류')
    day_s, month_s, year_s = re.sub(r'\s+', '', raw).split('/')
    year = int(year_s)
    if len(year_s) == 2:
        year += flight_date.year // 100 * 100
        if year > flight_date.year:
            year -= 100
    parsed = date(year, int(month_s), int(day_s))
    if parsed > flight_date:
        raise ValueError('운항일 이후 생년월일')
    return parsed.strftime('%Y.%m.%d')


def extract_cargolux(data, category='FM'):
    """PDF를 메모리에서 읽고 CV/C8 및 운항정보, 명부를 추출합니다.
    헤더를 확인하지 못하거나 운항정보가 섞인 파일은 다운로드하지 못하게 합니다.
    """
    rows, names, unresolved, blockers = [], [], [], []
    flight, route, flight_date, candidates = '', ('',''), None, 0
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for p, page in enumerate(pdf.pages, 1):
            text = page.extract_text() or ''
            if not text.strip():
                blockers.append(f'{p}페이지: 텍스트가 없는 PDF는 지원하지 않습니다.')
                continue
            if not re.search(r'\bOperator\s*:?\s*CARGOLUX\b', text, re.I):
                blockers.append(f'{p}페이지: CARGOLUX Operator를 확인할 수 없습니다.')
                continue
            f = FLIGHT.search(text)
            a = re.search(r'\bDeparture\s+from\s*:?\s*([A-Z]{3})\b', text, re.I)
            b = re.search(r'\bArrival\s+at\s*:?\s*([A-Z]{3})\b', text, re.I)
            current_date = parse_flight_date(text)
            if not (f and a and b and current_date):
                blockers.append(f'{p}페이지: CV/C8 편명, 운항일 또는 운항 구간 확인 실패.')
                continue
            current_flight = re.sub(r'\s+', '', f.group(1)).upper()
            current_route = (a.group(1).upper(), b.group(1).upper())
            if flight and (flight, route, flight_date) != (current_flight, current_route, current_date):
                blockers.append(f'{p}페이지: 서로 다른 운항정보가 포함되어 있습니다.')
                continue
            flight, route, flight_date = current_flight, current_route, current_date
            in_roster = False
            found_header = False
            for line in text.splitlines():
                if 'DECLARATION OF HEALTH' in line.upper() or 'FOR OFFICIAL USE' in line.upper():
                    break
                if HEADER.search(line):
                    in_roster = found_header = True
                    continue
                if not in_roster or not CANDIDATE.match(line):
                    continue
                candidates += 1
                m = ROW.match(line)
                if not m:
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 자동 해석 실패. 명부 하단 보정 행에 원본 정보를 입력하세요.')
                    continue
                d = m.groupdict()
                try:
                    birth = parse_birth_date(d['birth'], flight_date)
                except ValueError:
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 생년월일 오류. 명부 하단 보정 행을 수정하세요.')
                    continue
                # 대문자로 통일하기 전에 원본 대소문자를 이용합니다.
                full = strip_pic(d['name'])
                (last, first, middle), _, _ = cargolux_name_recommendation(full)
                nation = d['nation'].upper()
                rows.append([category,last,first,middle,nation,birth,d['gender'].upper(),'','P',d['passport'].upper(),nation,'',*route])
                names.append(full)
            if not found_header:
                blockers.append(f'{p}페이지: 지원하는 CARGOLUX 명부 헤더를 찾지 못했습니다.')
    if not candidates:
        blockers.append('승무원 후보 행을 찾지 못했습니다. 원본 GD 양식을 확인하세요.')
    return Extraction(pd.DataFrame(rows, columns=COLS), names, candidates, unresolved, blockers, flight, route, flight_date)
