"""ATLAS AIR 기존 V2.8 추출기. 날짜 내부 공백 오류 수정 유지."""
import io
import re
import pandas as pd
import pdfplumber
from config import COLS
from parsers.common import Extraction, DATE, parse_crew_date, extract_flight_date
from utils.name_parser import name_recommendation

ROW = re.compile(rf'^\s*(?:[A-Z]{{3}}\s+)?\d+\s+(?P<name>.+?)\s+(?P<role>[A-Z]{{1,3}})\s+(?P<passport>[A-Z0-9]+)\s+(?P<birth>{DATE})\s+(?P<gender>[MFUX])\s+(?P<nation>[A-Z]{{3}})\s+(?P<expiry>{DATE})(?:\s|$)', re.I)
CANDIDATE = re.compile(r'^\s*(?:[A-Z]{3}\s+)?\d+\s+\S', re.I)

def extract_pdf(data, category='FM'):
    rows, names, unresolved, blockers = [], [], [], []
    candidates = 0
    route = ('','')
    flight = ''
    flight_date = None
    # 업로드된 PDF를 디스크에 임시 저장하지 않고 메모리에서 읽습니다.
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for p, page in enumerate(pdf.pages, 1):
            text = page.extract_text() or ''
            if not text.strip():
                blockers.append(f'{p}페이지: 텍스트가 없습니다. 스캔 PDF는 지원하지 않습니다.')
                continue
            # 다른 항공사 문서가 ATLAS 추출기로 들어오는 것을 차단합니다.
            if re.search(r'\bOperator\s*:?\s*CARGOLUX\b', text, re.I):
                blockers.append(f'{p}페이지: CARGOLUX 카드를 선택하세요.')
                continue
            if re.search(r'\bOperator\s*:?\s*SILK\s+WAY\b', text, re.I):
                blockers.append(f'{p}페이지: SILK WAY 카드를 선택하세요.')
                continue
            # 출발지/도착지/편명 및 운항일을 페이지별로 비교합니다.
            a = re.search(r'Departure\s+from\s+([A-Z]{3})\b', text, re.I)
            b = re.search(r'Arrival\s+at\s+([A-Z]{3})\b', text, re.I)
            f = re.search(r'\bFlight\s+([A-Z0-9]+)\b', text, re.I)
            if f:
                current = f.group(1).upper()
                if re.fullmatch(r'(?:CV|C8)\d+[A-Z]?', current):
                    blockers.append(f'{p}페이지: CARGOLUX 카드를 선택하세요.')
                if flight and current != flight: blockers.append(f'{p}페이지: 서로 다른 편명입니다.')
                flight = flight or current
            current_date = extract_flight_date(text)
            if current_date:
                if flight_date and current_date != flight_date:
                    blockers.append(f'{p}페이지: 서로 다른 운항일입니다.')
                flight_date = flight_date or current_date
            page_route = (a.group(1).upper() if a else '', b.group(1).upper() if b else '')
            if all(page_route):
                if all(route) and page_route != route: blockers.append(f'{p}페이지: 다른 운항 구간이 포함되어 있습니다.')
                route = page_route
            elif any(page_route) or not all(route):
                blockers.append(f'{p}페이지: 출발/도착 코드를 확인할 수 없습니다.')
            # Restrict candidate detection to the roster area; allow continuation pages.
            in_roster = False
            for line in text.splitlines():
                if 'DECLARATION OF HEALTH' in line.upper() or 'FOR OFFICIAL USE' in line.upper():
                    break
                if 'PASSPORT' in line.upper() and 'NAME' in line.upper():
                    in_roster = True
                    continue
                m = ROW.match(line)
                if not m and not (in_roster and CANDIDATE.match(line)):
                    continue
                candidates += 1
                if not m:
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 자동 해석 실패. 명부 하단의 보정 행에 원본 정보를 입력하세요.')
                    continue
                d = m.groupdict()
                try:
                    birth, expiry = [parse_crew_date(d[k]) for k in ('birth','expiry')]
                except ValueError:
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 날짜 오류. 명부 하단의 보정 행에 원본 정보를 입력하세요.')
                    continue
                full = ' '.join(d['name'].upper().split())
                (last, first, middle), _, _ = name_recommendation(full)
                nation = d['nation'].upper()
                rows.append([category,last,first,middle,nation,birth,d['gender'].upper(),'','P',d['passport'].upper(),nation,expiry,*route])
                names.append(full)
    return Extraction(pd.DataFrame(rows, columns=COLS), names, candidates, unresolved, blockers, flight, route, flight_date)
