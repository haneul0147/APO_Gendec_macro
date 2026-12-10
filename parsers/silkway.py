"""SILK WAY WEST AIRLINES (7L) GD 추출기.
샘플의 승무원 영역을 좌표로 분리해 출발지/도착지/PAX 문구가 이름이나 여권에 섞이지 않게 합니다.
"""
import io
import re
from datetime import date
from statistics import median
import pandas as pd
import pdfplumber
from config import COLS
from parsers.common import Extraction
from utils.data_loader import read_alpha2_codes
from utils.name_parser import name_recommendation

# 영어 월 약어는 OS 언어 설정과 무관하게 처리합니다.
MONTHS = {name: i for i, name in enumerate('JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC'.split(), 1)}
OPERATOR = re.compile(r'\bOperator\s*:\s*SILK\s+WAY\s+WEST\s+AIRLINES\b', re.I)
FLIGHT = re.compile(r'\bFlight\s*(?:No\.?\s*)?:?\s*(7L)\s*(\d+[A-Z]?)\b', re.I)
FLIGHT_DATE = re.compile(r'\bDate\s*:\s*(\d{1,2})\s+([A-Z]{3})\s+(\d{4})\b', re.I)
BIRTH = re.compile(r'(\d{1,2})([A-Z]{3})(\d{2}|\d{4})', re.I)
PASSPORT = re.compile(r'[A-Z0-9]{1,14}')
# 샘플의 612pt 폭 페이지에서 승무원 영역 x=85.5~426.2.
# 양쪽 외곽선을 찾아 상대 좌표로 변환합니다. 내부 필드 경계는 샘플 기준입니다.
FIELD_EDGES = (0, (113-85.5)/340.7, (190-85.5)/340.7,
               (267-85.5)/340.7, (319-85.5)/340.7,
               (334-85.5)/340.7, (356-85.5)/340.7, 1)


def parse_flight_date(text):
    match = FLIGHT_DATE.search(text)
    if not match:
        raise ValueError('운항일 확인 실패')
    day, mon, year = match.groups()
    try:
        return date(int(year), MONTHS[mon.upper()], int(day))
    except (KeyError, ValueError) as exc:
        raise ValueError('운항일 오류') from exc


def parse_birth_date(raw, flight_date):
    """18FEB87 -> 1987.02.18. 두 자리 연도는 기존 CARGOLUX와 동일한 정책."""
    match = BIRTH.fullmatch(re.sub(r'\s+', '', raw).upper())
    if not match or not flight_date:
        raise ValueError('생년월일 형식 오류')
    day, mon, year_text = match.groups()
    year = int(year_text)
    if len(year_text) == 2:
        year += flight_date.year // 100 * 100
        if year > flight_date.year:
            year -= 100
    try:
        value = date(year, MONTHS[mon], int(day))
    except (KeyError, ValueError) as exc:
        raise ValueError('유효하지 않은 생년월일') from exc
    if value > flight_date:
        raise ValueError('운항일 이후 생년월일')
    return value.strftime('%Y.%m.%d')


def passport_tokens(raw):
    """여권 필드 안에서만 슬래시/공백으로 나눕니다. 이름의 F/M과 무관합니다."""
    tokens = [s for s in re.split(r'\s*/\s*|\s+', raw.strip().upper()) if s]
    if any(not PASSPORT.fullmatch(s) for s in tokens):
        raise ValueError('여권번호 형식 확인 필요')
    return tokens


def select_passport(values):
    """단일 번호는 그대로, 복수 번호는 유일한 S 시작 번호를 선택합니다."""
    if not values or any(not PASSPORT.fullmatch(v) for v in values):
        raise ValueError('여권번호 확인 필요')
    if len(values) == 1:
        return values[0]
    selected = [v for v in values if v.startswith('S')]
    if len(selected) != 1:
        raise ValueError('복수 여권 중 S 시작 번호가 없거나 여러 개입니다. 직접 확인하세요.')
    return selected[0]


def convert_country(raw, mapping):
    code = raw.strip().upper()
    if re.fullmatch(r'[A-Z]{3}', code):
        return code  # 기존 APIS 검증에서 허용 여부 확인
    if code in mapping:
        return mapping[code]
    raise ValueError('국가 2자리 코드 매핑 없음. 원본 확인 필요')


def crew_lines(page):
    """NAMES OF CREW 헤더를 둘러싼 외곽선을 기준으로 승무원 표만 읽습니다.
    다른 레이아웃을 억지로 적용하지 않고, 외곽선/헤더를 못 찾으면 오류 처리합니다.
    """
    words = page.extract_words(x_tolerance=1, y_tolerance=2)
    anchors = [w for w in words if w['text'].upper() == 'NAMES']
    anchor = next((w for w in anchors if any(v['text'].upper() == 'CREW' and abs(v['top']-w['top']) < 3 for v in words)), None)
    if anchor is None:
        raise ValueError('NAMES OF CREW 헤더를 찾지 못했습니다.')
    ax = (anchor['x0'] + anchor['x1']) / 2
    ay = (anchor['top'] + anchor['bottom']) / 2
    edges = [e for e in page.edges if e['orientation'] == 'v' and e['top'] <= ay <= e['bottom'] and e['bottom']-e['top'] > 50]
    lefts = [e for e in edges if e['x0'] < ax]
    rights = [e for e in edges if e['x0'] > ax]
    if not lefts or not rights:
        raise ValueError('승무원 표의 좌우 경계를 찾지 못했습니다.')
    left = max(lefts, key=lambda e: e['x0']); right = min(rights, key=lambda e: e['x0'])
    x0, x1 = left['x0'], right['x0']
    if x1-x0 < 150:
        raise ValueError('지원하지 않는 승무원 표 너비입니다.')
    # 헤더 아래부터 외곽선 끝까지만 읽어 다른 문구를 배제합니다.
    bottom = min(left['bottom'], right['bottom'])
    body = [w for w in words if anchor['bottom'] < w['top'] and w['bottom'] <= bottom+1
            and x0 <= (w['x0']+w['x1'])/2 < x1]
    if not body:
        return []
    # 세로 중심이 비슷한 단어를 같은 행으로 묶습니다. 원본의 글자 미세 오차 허용.
    lines = []
    for w in sorted(body, key=lambda w: ((w['top']+w['bottom'])/2, w['x0'])):
        y = (w['top']+w['bottom'])/2
        if not lines or abs(y-lines[-1][0]) > 3:
            lines.append((y, []))
        lines[-1][1].append(w)
    out = []
    bounds = [x0+(x1-x0)*f for f in FIELD_EDGES]
    for y, ws in lines:
        fields = [[] for _ in range(7)]
        for w in sorted(ws, key=lambda w:w['x0']):
            # 시작 위치를 사용해 긴 성씨/이름을 옆 칸으로 오분류하지 않도록 합니다.
            x = w['x0']
            j = next((j for j in range(7) if bounds[j]-0.1 <= x < bounds[j+1]-0.1), None)
            if j is None:
                raise ValueError('승무원 필드 위치 확인 실패')
            fields[j].append(w['text'])
        out.append((y, tuple(' '.join(f) for f in fields)))
    return out


def group_crew_lines(lines):
    """직책/이름/생년월일 등의 새 행을 기준으로 여권 줄을 연결합니다.
    여권만 있는 줄은 바로 위 승무원과 가까운 경우에만 연결합니다.
    잘못 연결할 가능성이 있는 줄은 전역 오류로 반환해 다운로드를 막습니다.
    """
    groups, blockers = [], []
    previous_y = None
    # 샘플의 줄 간격은 약 10pt; 실제 줄 간격 기반의 제한(최대 20pt).
    diffs = [b[0]-a[0] for a,b in zip(lines, lines[1:]) if b[0]-a[0]>3]
    limit = min(20, max(12, median(diffs)*1.6)) if diffs else 15
    for y, fields in lines:
        role, last, given, birth, gender, nation, passport = fields
        if any(fields[:6]):
            groups.append({'fields':fields, 'passports':[passport], 'bad':False})
        elif passport:
            if not groups or previous_y is None or y-previous_y > limit:
                blockers.append('연결할 승무원을 확정할 수 없는 별도 여권번호 행이 있습니다.')
            else:
                groups[-1]['passports'].append(passport)
        previous_y = y
    return groups, blockers


def extract_silkway(data, category='FM'):
    """실제 7L 편명/운항일/구간 및 승무원을 추출합니다. PDF는 메모리에서만 읽습니다."""
    mapping = read_alpha2_codes()
    rows, names, unresolved, blockers = [], [], [], []
    flight, route, flight_date, candidates = '', ('',''), None, 0
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for p, page in enumerate(pdf.pages, 1):
            text = page.extract_text() or ''
            if not OPERATOR.search(text):
                blockers.append(f'{p}페이지: SILK WAY WEST AIRLINES Operator를 확인할 수 없습니다.')
                continue
            f = FLIGHT.search(text)
            a = re.search(r'\bDeparture\s+from\s*:\s*([A-Z]{3})\b', text, re.I)
            b = re.search(r'\bArrival\s+at\s*:\s*([A-Z]{3})\b', text, re.I)
            try:
                current_date = parse_flight_date(text)
                if not (f and a and b):
                    raise ValueError('7L 편명 또는 운항 구간 확인 실패')
                current_flight = ''.join(f.groups()).upper()  # 7L 0128 -> 7L0128 (0 유지)
                current_route = (a.group(1).upper(), b.group(1).upper())
                if flight and (flight, route, flight_date) != (current_flight, current_route, current_date):
                    raise ValueError('서로 다른 운항정보가 포함되어 있습니다.')
                flight, route, flight_date = current_flight, current_route, current_date
                groups, page_errors = group_crew_lines(crew_lines(page))
                blockers.extend(f'{p}페이지: {e}' for e in page_errors)
            except ValueError as exc:
                blockers.append(f'{p}페이지: {exc}')
                continue
            for group in groups:
                candidates += 1
                role, last, given, birth, gender, nation, _ = group['fields']
                # 직책은 별도 좌표에서 읽어 이름에 넣지 않으며 Excel에서도 공란입니다.
                if not re.fullmatch(r'[A-Z][A-Z0-9./-]{0,15}', role.upper()) or not last or not given:
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 직책/이름 위치 확인 실패. 보정 행을 입력하세요.')
                    continue
                if not re.fullmatch(r'[MFUX]', gender.upper()):
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 성별 확인 필요. 보정 행을 입력하세요.')
                    continue
                # 샘플의 성과 이름 좌표를 활용해 쉼표로 경계 표시. 기존 이름 수정 UI와 호환됩니다.
                full = f'{last}, {given}'
                (last, first, middle), _, _ = name_recommendation(full)
                try:
                    birth = parse_birth_date(birth, flight_date)
                except ValueError:
                    birth = ''
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 생년월일을 직접 확인하세요.')
                try:
                    nation = convert_country(nation, mapping)
                except ValueError:
                    nation = ''
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 국가코드를 직접 확인하세요.')
                try:
                    passports = [v for raw in group['passports'] for v in passport_tokens(raw)]
                    passport = select_passport(passports)
                except ValueError as exc:
                    passport = ''
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: {exc}')
                rows.append([category,last,first,middle,nation,birth,gender.upper(),'','P',passport,nation,'',*route])
                names.append(full)
    if not candidates:
        blockers.append('SILK WAY 승무원 후보 행을 찾지 못했습니다.')
    return Extraction(pd.DataFrame(rows, columns=COLS), names, candidates, unresolved, blockers, flight, route, flight_date)
