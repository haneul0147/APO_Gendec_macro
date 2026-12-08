"""APIS GD SYSTEM V2.4 — Atlas Gendec PDF를 APIS 엑셀로 변환하는 로컬 프로그램.

유지보수 안내:
1. 화면 크기/색상은 아래 UI_* 설정값에서 변경합니다.
2. 엑셀 출력 크기는 EXCEL_* 설정값에서 변경합니다.
3. PDF 추출 → 이름 추천 → 표 수정 → 검증 → XLSX 다운로드 순서입니다.
4. 개인정보는 외부 API로 전송하지 않습니다. 실제 여권과 대조 후 저장하세요.
5. 자체 테스트: python APIS_GD.py --self-test
"""
# 표준 라이브러리: 파일 경로, 메모리 버퍼, XML 패키지 처리, 날짜 및 상태 식별.
from copy import deepcopy
import hashlib
from html import escape  # 다운로드 안내의 파일명을 안전하게 HTML로 표시
import io
import json
import posixpath
import re
import sys
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

# 외부 라이브러리: 표 데이터(pandas), PDF 텍스트(pdfplumber), 엑셀 XML(lxml).
import pandas as pd
import pdfplumber
from lxml import etree as ET

# 원본 엑셀은 실행 위치가 아니라 이 Python 파일의 위치를 기준으로 찾습니다.
BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / 'templates' / 'APIS.xlsm'

# 원본 APIS XLSM을 허용된 경로에서 찾아 바이너리로 읽습니다.
def load_local_template():
    for path in (TEMPLATE_PATH, BASE_DIR / 'APIS.xlsm', BASE_DIR / 'APIS _매크로.xlsm'):
        if path.is_file():
            return path.read_bytes()
    raise FileNotFoundError('APIS 원본 양식 없음')
# APIS A~N열 순서: 직책/만료일은 출력 시 공란이어도 열 위치를 보존해야 합니다.
COLS = ['구분*','Last이름*','First이름','Middle이름','국적*','생년월일*','성별*','직책','여권종류*','여권번호*','발급국가*','만료일자','탑승지*','도착지*']
NAME_COLS = COLS[1:4]
CATEGORY_OPTIONS = ('FM', 'DDT')
UI_CATEGORY_WIDTH_PX = 124  # 표 안의 FM / DDT 드롭다운 열 너비
# ===== 화면/엑셀 크기 설정 (수정할 숫자는 이곳에 모았습니다) =====
UI_UPLOAD_TITLE_PX = 26        # Gendec PDF 업로드 제목
UI_UPLOAD_HEIGHT_PX = 270       # 업로드 전 드롭 영역 높이
UI_UPLOAD_COMPACT_HEIGHT_PX = 76 # 업로드 후 드롭 영역 높이
UI_UPLOAD_COMPACT_TITLE_PX = 20  # 업로드 후 제목 크기
UI_UPLOAD_COMPACT_BUTTON_HEIGHT_PX = 36 # 업로드 후 Upload 버튼 높이
UI_UPLOAD_COMPACT_BUTTON_FONT_PX = 14   # 업로드 후 Upload 글자 크기
UI_UPLOAD_COMPACT_ICON_PX = 18   # 업로드 후 아이콘 크기
UI_DOWNLOAD_GAP_PX = 32         # 이름 수정과 다운로드 영역 사이 여백
UI_UPLOAD_BORDER_PX = 3        # 점선 테두리 두께
UI_UPLOAD_BUTTON_FONT_PX = 20   # Upload 글자 크기
UI_UPLOAD_BUTTON_HEIGHT_PX = 64 # Upload 버튼 높이
UI_UPLOAD_ICON_PX = 30         # Upload 아이콘 크기
UI_FLIGHT_FONT_PX = 34         # 편명 / 운항일 값 크기
UI_METRIC_LABEL_PX = 19        # 편명 / 운항일 라벨 크기
UI_EXPANDER_HEIGHT_PX = 86      # 이름 수정 펼침 영역 높이
UI_EXPANDER_FONT_PX = 22        # 이름 수정 글자 크기
UI_CONFIRM_HEIGHT_PX = 84      # 확인 및 다운로드 버튼 높이
UI_CONFIRM_FONT_PX = 24        # 최종 확인 버튼 글자 크기
UI_CONFIRM_BG = '#E4EEF8'       # 확인 버튼 배경 (옅은 파란색)
UI_CONFIRM_HOVER_BG = '#D3E3F3' # 마우스 올렸을 때 배경
UI_CONFIRM_TEXT = '#244664'     # 확인 버튼 글자 색상
UI_CONFIRM_BORDER = '#B8CDE2'   # 확인 버튼 테두리
UI_TABLE_ROW_PX = 54            # 웹 표 한 행 높이
UI_TABLE_MIN_PX = 240           # 웹 표 최소 높이
UI_TABLE_MAX_PX = 880           # 웹 표 최대 높이
UI_TABLE_NAME_WIDTH_PX = 200    # 웹 표 이름 열 너비
UI_TABLE_OTHER_WIDTH_PX = 140   # 웹 표 기타 열 너비

UI_TABLE_HEADER_PX = 54        # 웹 표 컬럼 제목 행 높이
UI_TABLE_FONT_PX = 16          # 웹 표 본문 글자 크기
UI_TABLE_HEADER_FONT_PX = 15   # 웹 표 컬럼 제목 글자 크기
UI_CATEGORY_FONT_PX = 16       # FM/DDT 드롭다운 글자 크기
UI_CATEGORY_HEIGHT_PX = 38     # FM/DDT 드롭다운 높이 (행 높이보다 작게)
UI_DOWNLOAD_NOTE_FONT_PX = 17  # 다운로드 파일명/안내 문구 글자 크기

# 엑셀 파일 자체의 크기 설정. Streamlit 표 크기와는 별개입니다.
EXCEL_GROUP_HEIGHT_PT = 32     # 엑셀 1행 (기존 4행)
EXCEL_HEADER_HEIGHT_PT = 34    # 엑셀 2행 (기존 5행)
EXCEL_DATA_HEIGHT_PT = 25      # 엑셀 승무원 행 높이
EXCEL_GROUP_FONT_PT = 15       # 엑셀 그룹 제목 글자 크기
EXCEL_HEADER_FONT_PT = 12      # 엑셀 컬럼 제목 글자 크기
EXCEL_DATA_FONT_PT = 12        # 엑셀 본문 글자 크기
EXCEL_WIDTHS = (9, 32, 25, 28, 12, 14, 10, 10, 13, 21, 14, 13, 12, 12)
FIRST_DATA_ROW = 3             # 엑셀 최초 데이터 행: 제목 2행 바로 아래
TEMPLATE_DATA_ROW = 6          # 원본 템플릿 데이터/예시 시작행
# PDF 한 행의 날짜/승무원 정보를 추출하는 정규표현식. 항공사 양식 변경 시 검토합니다.
DATE = r'\d{1,2}/\d{1,2}/\d{4}'
ROW = re.compile(rf'^\s*(?:[A-Z]{{3}}\s+)?\d+\s+(?P<name>.+?)\s+(?P<role>[A-Z]{{1,3}})\s+(?P<passport>[A-Z0-9]+)\s+(?P<birth>{DATE})\s+(?P<gender>[MFUX])\s+(?P<nation>[A-Z]{{3}})\s+(?P<expiry>{DATE})(?:\s|$)', re.I)
CANDIDATE = re.compile(r'^\s*(?:[A-Z]{3}\s+)?\d+\s+\S', re.I)


# 빈 값(NaN)을 빈 문자열로 바꾸고 양쪽 공백을 정리합니다.
def clean(value):
    return '' if pd.isna(value) else str(value).strip()


# 이름 자동 추천에 사용하는 소규모 성씨/이름 사전 (공식 이름 DB가 아님).
# 추정된 이름 분리는 여권과 대조하기 전까지 확정값이 아닙니다.
SURNAME_HINTS = set("""
SANCHEZ ROJAS GARCIA LOPEZ MARTINEZ RODRIGUEZ GONZALEZ HERNANDEZ
PEREZ GOMEZ FERNANDEZ DIAZ TORRES RAMIREZ FLORES RIVERA CRUZ
MORALES VARGAS CASTILLO ORTIZ ROMERO SILVA ALVAREZ MENDOZA
GUTIERREZ RUIZ MEDINA REYES CASTRO VEGA PFLUCKER SICHERI
""".split())
GIVEN_HINTS = set("""
VICTOR ERIK AUGUSTO JUAN CARLOS JOSE LUIS MIGUEL ANGEL MARIA ANA
PEDRO PABLO JORGE DIEGO ANDRES ALEJANDRO DAVID DANIEL MANUEL
ANTONIO FRANCISCO JAVIER ROBERTO RAFAEL FERNANDO ALBERTO
JOHN GEORGE JESSE ROBERT WAYNE JASON NICHOLAS TRAVIS STERLING
JAMES MICHAEL WILLIAM THOMAS PETER PAUL MARK JOSEPH
""".split())
PARTICLE_PREFIXES = [('VAN','DER'), ('VAN','DEN'), ('DE','LA'), ('DE','LOS'),
                     ('DE','LAS'), ('VON','DER'), ('VAN',), ('VON',), ('DE',),
                     ('DEL',), ('DA',), ('DOS',), ('DI',)]


# 이름을 대문자로 정리하고 별표와 불필요한 공백을 제거합니다.
def clean_name(full_name):
    # GD의 별표(*)는 주석 기호이므로 이름에서 제외합니다.
    # 아포스트로피, 하이픈, 악센트와 분리 기준인 쉼표는 유지합니다.
    text = ' '.join(str(full_name).upper().replace('*', '').split())
    return re.sub(r'\s*,\s*', ', ', text).strip()


# 정리된 이름을 단어 목록으로 변환해 이름 길이와 분리 후보를 계산합니다.
def name_words(full_name):
    return clean_name(full_name).replace(',', ' ').split()


# 쉼표 → 복합 성씨 접두어 → 이름 사전 → 기본 분리 순으로 추천합니다. 반환값은 이름 3개, 판단 근거, 검토 유형입니다.
def name_recommendation(full_name):
    text = clean_name(full_name)
    words = name_words(text)
    if not words:
        return ('', '', ''), '이름 없음', 'required'
    # 쉼표가 있으면 앞부분 전체가 Last Name이라는 GD 표기 규칙을 우선합니다.
    if ',' in text:
        last, given = text.split(',', 1)
        firsts = given.replace(',', ' ').split()
        if last.strip() and firsts:
            reason = '쉼표 앞 전체를 Last Name으로 인식'
            if text.count(',') > 1:
                reason += ' · 쉼표가 여러 개이므로 여권 대조 필요'
            return (last.strip(), firsts[0], ' '.join(firsts[1:])), reason, 'required'
        return (words[0], ' '.join(words[1:2]), ' '.join(words[2:])), '쉼표 앞 또는 뒤 이름 누락', 'required'
    if len(words) == 1:
        return (words[0], '', ''), '단일 이름 · 여권 확인 필요', 'required'
    # VAN DER, DE LA 등의 성씨 접두어를 먼저 확인합니다.
    for prefix in PARTICLE_PREFIXES:
        n = len(prefix) + 1
        if tuple(words[:len(prefix)]) == prefix and len(words) > n:
            return (' '.join(words[:n]), words[n], ' '.join(words[n+1:])), '복합 성씨 접두어 기반 추천', 'required'
    # 쉼표가 없는 경우 사전에 있는 두 번째 성씨와 세 번째 이름을 이용해 추정합니다.
    if len(words) >= 3 and words[1] in SURNAME_HINTS and words[2] in GIVEN_HINTS:
        return (' '.join(words[:2]), words[2], ' '.join(words[3:])), '성씨 및 이름 패턴 기반 추천 (확정 아님)', 'required'
    parts = (words[0], words[1], ' '.join(words[2:]))
    if len(words) >= 4:
        return parts, '구분 불확실 · 기본 분리 임시 적용', 'required'
    if len(words) == 3:
        return parts, '일반 3단어 분리 · 복합 성씨 여부 확인 가능', 'optional'
    return parts, '일반 2단어 분리', 'simple'


# 가능한 Last/First/Middle 분리 조합을 생성합니다. 현재 UI에서는 직접 수정 방식을 사용합니다.
def name_options(full_name):
    words = name_words(full_name)
    if ',' in clean_name(full_name):
        return [name_recommendation(full_name)[0]]
    if len(words) < 2:
        return [(' '.join(words), '', '')]
    return [(' '.join(words[:i]), ' '.join(words[i:j]), ' '.join(words[j:]))
            for i in range(1, len(words)) for j in range(i+1, len(words)+1)]


# PDF 추출 결과(명부, 인원, 오류, 운항 정보)를 하나로 묶는 자료 구조.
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


# PDF 페이지별로 운항 정보 및 승무원 행을 추출하고, 누락/불일치를 기록합니다.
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
            # 출발지/도착지/편명 및 운항일을 페이지별로 비교합니다.
            a = re.search(r'Departure\s+from\s+([A-Z]{3})\b', text, re.I)
            b = re.search(r'Arrival\s+at\s+([A-Z]{3})\b', text, re.I)
            f = re.search(r'\bFlight\s+([A-Z0-9]+)\b', text, re.I)
            if f:
                current = f.group(1).upper()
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
                    birth, expiry = [datetime.strptime(d[k], '%m/%d/%Y').strftime('%Y.%m.%d') for k in ('birth','expiry')]
                except ValueError:
                    unresolved.append(f'{p}페이지, 후보 {candidates}번: 날짜 오류. 명부 하단의 보정 행에 원본 정보를 입력하세요.')
                    continue
                full = ' '.join(d['name'].upper().split())
                (last, first, middle), _, _ = name_recommendation(full)
                nation = d['nation'].upper()
                rows.append([category,last,first,middle,nation,birth,d['gender'].upper(),'','P',d['passport'].upper(),nation,expiry,*route])
                names.append(full)
    return Extraction(pd.DataFrame(rows, columns=COLS), names, candidates, unresolved, blockers, flight, route, flight_date)

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def tag(name): return '{'+NS+'}'+name

# 검증된 명부를 원본 양식 기반의 매크로 없는 XLSX로 내보냅니다. 실제 데이터는 3행부터 입력합니다.
def export_apis(template, df, date_format='%y%m%d'):
    countries, airports = read_template_codes(template)
    errors, _ = validate(df, countries, airports)
    if errors: raise ValueError('유효하지 않은 명부')
    if date_format != '%y%m%d': raise ValueError('APIS 날짜 형식은 YYMMDD 고정')
    # 매크로 없는 XLSX 사본을 메모리에서 생성하며 원본 XLSM은 덮어쓰지 않습니다.
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(template)) as src:
        book = ET.fromstring(src.read('xl/workbook.xml'))
        sheet = next(s for s in book.find(tag('sheets')) if s.get('name')=='승무원명부_입력용')
        rid = sheet.get('{'+RNS+'}id')
        rels = ET.fromstring(src.read('xl/_rels/workbook.xml.rels'))
        target = next(r.get('Target') for r in rels if r.get('Id')==rid)
        path = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
        root = ET.fromstring(src.read(path)); sd = root.find(tag('sheetData'))
        existing = {int(r.get('r')):r for r in sd}
        # 예시 행이 아닌 원래 실제 입력 행(9행)의 셀 서식을 가져옵니다.
        styles = {re.sub(r'\d+','',c.get('r','')):c.get('s')
                  for c in existing.get(9, []) if c.tag == tag('c')}
        for letter in ('H', 'L'):
            styles.setdefault(letter, styles.get('A'))
        # Remove instruction rows 1–3 and all old crew/example data. Move
        # original group/column headings from 4/5 to 1/2, retaining fills/borders.
        for n, r in list(existing.items()):
            if n not in (4, 5):
                sd.remove(r)
                continue
            r.set('r', str(n - 3))
            for c in r.findall(tag('c')):
                c.set('r', re.sub(r'\d+$', str(n - 3), c.get('r')))
        existing = {int(r.get('r')): r for r in sd}
        merges = root.find(tag('mergeCells'))
        if merges is not None:
            for m in list(merges):
                if m.get('ref') == 'A1:N3':
                    merges.remove(m)
                else:
                    m.set('ref', re.sub(r'\d+', lambda x: str(int(x.group()) - 3), m.get('ref')))
            merges.set('count', str(len(merges)))

        # Clone cell styles with bigger fonts, leaving the hidden code sheet unchanged.
        style_root = ET.fromstring(src.read('xl/styles.xml'))
        fonts = style_root.find(tag('fonts'))
        xfs = style_root.find(tag('cellXfs'))
        style_cache = {}
        # 기존 셀 스타일을 복제하고 폰트 크기/세로 정렬만 변경합니다. 동일 스타일은 재사용합니다.
        def larger_style(style_id, size):
            key = (int(style_id or 0), size)
            if key not in style_cache:
                xf = deepcopy(xfs[key[0]])
                font = deepcopy(fonts[int(xf.get('fontId', '0'))])
                sz = font.find(tag('sz'))
                if sz is None:
                    sz = ET.SubElement(font, tag('sz'))
                sz.set('val', str(size))
                xf.set('fontId', str(len(fonts)))
                xf.set('applyFont', '1')
                fonts.append(font)
                alignment = xf.find(tag('alignment'))
                if alignment is None:
                    alignment = ET.Element(tag('alignment'))
                    protection = xf.find(tag('protection'))
                    if protection is not None:
                        xf.insert(xf.index(protection), alignment)
                    else:
                        xf.append(alignment)
                alignment.set('vertical', 'center')
                xf.set('applyAlignment', '1')
                style_cache[key] = str(len(xfs))
                xfs.append(xf)
            return style_cache[key]
        for n, height, font_size in ((1, EXCEL_GROUP_HEIGHT_PT, EXCEL_GROUP_FONT_PT),
                                      (2, EXCEL_HEADER_HEIGHT_PT, EXCEL_HEADER_FONT_PT)):
            r = existing[n]
            r.set('ht', str(height)); r.set('customHeight', '1')
            for c in r.findall(tag('c')):
                c.set('s', larger_style(c.get('s'), font_size))
        # Keep original text alignment/number formats per column.
        cols = root.find(tag('cols'))
        originals = list(cols)
        cols[:] = []
        for idx, width in enumerate(EXCEL_WIDTHS, 1):
            orig = next((c for c in originals if int(c.get('min')) <= idx <= int(c.get('max'))), None)
            col = deepcopy(orig) if orig is not None else ET.Element(tag('col'))
            col.set('min', str(idx)); col.set('max', str(idx))
            col.set('width', str(width)); col.set('customWidth', '1')
            cols.append(col)
        for orig in originals:
            if int(orig.get('max')) > 14:
                col = deepcopy(orig); col.set('min', str(max(15, int(orig.get('min'))))); cols.append(col)
        for n,values in enumerate(df[COLS].itertuples(index=False,name=None), FIRST_DATA_ROW):
            r = existing.get(n)
            if r is None:
                r=ET.Element(tag('row'),r=str(n)); sd.append(r)
            r.set('ht', str(EXCEL_DATA_HEIGHT_PT)); r.set('customHeight', '1')
            cells={c.get('r'):c for c in r.findall(tag('c'))}
            for idx,value in enumerate(values):
                letter=chr(65+idx); ref=f'{letter}{n}'; c=cells.get(ref)
                if c is None:
                    c=ET.SubElement(r,tag('c'),r=ref)
                    c.set('s', larger_style(styles.get(letter), EXCEL_DATA_FONT_PT))
                value='' if pd.isna(value) else str(value).strip()
                # H열(직책), L열(만료일)은 공란으로 저장하되 열 위치는 유지합니다.
                if idx in (7,11): value = ''
                if idx == 5 and value: value=datetime.strptime(value,'%Y.%m.%d').strftime(date_format)
                if value:
                    c.set('t','inlineStr'); ET.SubElement(ET.SubElement(c,tag('is')),tag('t')).text=value
            # Maintain Excel cell order.
            # 엑셀 열 문자(A, B 등)를 숫자로 변환해 XML 셀 순서를 유지합니다.
            def colnum(c):
                k=0
                for ch in re.match(r'[A-Z]+',c.get('r','A1')).group(): k=k*26+ord(ch)-64
                return k
            r[:]=sorted(r,key=lambda c: colnum(c) if c.tag==tag('c') else 999999)
        fonts.set('count', str(len(fonts))); xfs.set('count', str(len(xfs)))
        sd[:]=sorted(sd,key=lambda r:int(r.get('r')))
        dim=root.find(tag('dimension'))
        if dim is not None:
            refs = [re.fullmatch(r'([A-Z]+)(\d+)', c.get('r','')) for c in sd.iter(tag('c'))]
            refs = [m for m in refs if m]
            last = max(int(m.group(2)) for m in refs)
            col = max((m.group(1) for m in refs), key=lambda x: (len(x), x))
            dim.set('ref', f'A1:{col}{last}')
        # Extend the existing validation rules to all data rows, excluding headers.
        for dv in root.iter(tag('dataValidation')):
            columns = re.findall(r'([A-Z]+)\d+', dv.get('sqref',''))
            if columns and len(set(columns)) == 1:
                col = columns[0]
                dv.set('sqref', f'{col}{FIRST_DATA_ROW}:{col}1048576')
        for sqref in root.iter('{http://schemas.microsoft.com/office/excel/2006/main}sqref'):
            if sqref.text:
                sqref.text = re.sub(r'([A-Z]+)\d+(:[A-Z]+1048576)',
                                    lambda m: f'{m.group(1)}{FIRST_DATA_ROW}{m.group(2)}', sqref.text)
        for view in root.iter(tag('sheetView')):
            view.set('topLeftCell', 'A1')
        for selection in root.iter(tag('selection')):
            selection.set('activeCell', f'A{FIRST_DATA_ROW}')
            selection.set('sqref', f'A{FIRST_DATA_ROW}')
        # 엑셀 데이터 유효성 검사가 참조하는 숨겨진 코드 시트는 유지합니다.
        code_path = sheet_path(src, '코드')
        code_root = ET.fromstring(src.read(code_path))
        shared = list(ET.fromstring(src.read('xl/sharedStrings.xml')))
        # Convert retained shared-string cells to inline strings, so removed GD/sample
        # data cannot remain hidden in the sharedStrings table.
        for ws in (root, code_root):
            for c in ws.iter(tag('c')):
                if c.get('t') == 's':
                    v = c.find(tag('v'))
                    if v is None or v.text is None: continue
                    si = shared[int(v.text)]
                    c.remove(v)
                    c.set('t', 'inlineStr')
                    inline = ET.SubElement(c, tag('is'))
                    for child in si:
                        inline.append(ET.fromstring(ET.tostring(child)))
            # Rich text in starred header labels can override the cell font.
            if ws is root:
                for r in sd:
                    row_number = int(r.get('r'))
                    if row_number not in (1, 2):
                        continue
                    size = EXCEL_GROUP_FONT_PT if row_number == 1 else EXCEL_HEADER_FONT_PT
                    for run_props in r.iter(tag('rPr')):
                        sz = run_props.find(tag('sz'))
                        if sz is None:
                            sz = ET.SubElement(run_props, tag('sz'))
                        sz.set('val', str(size))
            props = ws.find(tag('sheetPr'))
            if props is not None: props.attrib.pop('codeName', None)
        # Remove sheets and their relationships, and convert the package to XLSX.
        removed = {'xl/vbaProject.bin', 'xl/sharedStrings.xml'}
        for sh in list(book.find(tag('sheets'))):
            if sh.get('name') in ('승무원명부_입력용', '코드'): continue
            sh_path = sheet_path(src, sh.get('name'))
            removed.add(sh_path)
            sh_rels = posixpath.join(posixpath.dirname(sh_path), '_rels', posixpath.basename(sh_path)+'.rels')
            if sh_rels in src.namelist():
                removed.add(sh_rels)
                for rel in ET.fromstring(src.read(sh_rels)):
                    if rel.get('TargetMode') != 'External':
                        t = rel.get('Target')
                        removed.add(t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(sh_path), t)))
            book.find(tag('sheets')).remove(sh)
        for view in book.iter(tag('workbookView')):
            view.set('activeTab','0'); view.set('firstSheet','0')
        for props in book.iter(tag('workbookPr')): props.attrib.pop('codeName', None)
        for props in book.iter(tag('fileVersion')): props.attrib.pop('codeName', None)
        for rel in list(rels):
            t = rel.get('Target')
            resolved = t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/'+t)
            if resolved in removed: rels.remove(rel)
        ct = ET.fromstring(src.read('[Content_Types].xml'))
        for item in list(ct):
            part = item.get('PartName','').lstrip('/')
            if part in removed: ct.remove(item)
            elif part == 'xl/workbook.xml':
                item.set('ContentType','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml')
        app = ET.fromstring(src.read('docProps/app.xml'))
        ep = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'
        vt = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
        heading = app.find(f'{{{ep}}}HeadingPairs')
        if heading is not None:
            for n in heading.iter(f'{{{vt}}}i4'): n.text = '2'
        titles = app.find(f'{{{ep}}}TitlesOfParts')
        if titles is not None:
            vector = titles.find(f'{{{vt}}}vector')
            if vector is not None:
                vector[:] = []
                vector.set('size','2')
                for name in ('승무원명부_입력용','코드'): ET.SubElement(vector,f'{{{vt}}}lpstr').text = name
        updates = {path:root, code_path:code_root, 'xl/styles.xml':style_root, 'xl/workbook.xml':book,
                   'xl/_rels/workbook.xml.rels':rels, '[Content_Types].xml':ct, 'docProps/app.xml':app}
        with zipfile.ZipFile(out,'w') as dst:
            for item in src.infolist():
                if item.filename in removed: continue
                data = ET.tostring(updates[item.filename], encoding='UTF-8', xml_declaration=True, standalone=True) if item.filename in updates else src.read(item.filename)
                dst.writestr(item, data)
    return out.getvalue()


# 워크북 관계 파일을 이용해 이름에 해당하는 시트 XML 경로를 찾습니다.
def sheet_path(src, name):
    book = ET.fromstring(src.read('xl/workbook.xml'))
    sheet = next((s for s in book.find(tag('sheets')) if s.get('name') == name), None)
    if sheet is None:
        raise ValueError(f'필수 시트 없음: {name}')
    rid = sheet.get('{'+RNS+'}id')
    rels = ET.fromstring(src.read('xl/_rels/workbook.xml.rels'))
    target = next(r.get('Target') for r in rels if r.get('Id') == rid)
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)


# 원본 양식의 구조를 확인하고 숨겨진 코드 시트에서 국가/공항 허용값을 읽습니다.
def read_template_codes(template):
    """Use the exact APIS template code lists instead of generic ISO/IATA guesses."""
    with zipfile.ZipFile(io.BytesIO(template)) as src:
        if 'xl/vbaProject.bin' not in src.namelist():
            raise ValueError('VBA 매크로가 포함된 원본 XLSM이 아닙니다.')
        shared = []
        if 'xl/sharedStrings.xml' in src.namelist():
            shared = [''.join(s.itertext()) for s in ET.fromstring(src.read('xl/sharedStrings.xml'))]
        # 공유 문자열/인라인 문자열/일반 셀의 값을 읽는 XML 내부 보조 함수입니다.
        def value(c):
            v = c.findtext(tag('v'), default='')
            if c.get('t') == 's': return shared[int(v)] if v else ''
            if c.get('t') == 'inlineStr': return ''.join(c.find(tag('is')).itertext())
            return v
        roster = ET.fromstring(src.read(sheet_path(src, '승무원명부_입력용')))
        cells = {c.get('r'):value(c) for c in roster.iter(tag('c')) if c.get('r') in {f'{chr(65+i)}5' for i in range(14)}}
        if [cells.get(f'{chr(65+i)}5') for i in range(14)] != COLS:
            raise ValueError('APIS 5행 컬럼 구조가 기존 양식과 다릅니다.')
        # Refuse to erase formulas in the target data area.
        for c in roster.iter(tag('c')):
            m = re.fullmatch(r'[A-N](\d+)', c.get('r',''))
            if m and int(m.group(1)) >= TEMPLATE_DATA_ROW and c.find(tag('f')) is not None:
                raise ValueError('명부 데이터 영역에 수식이 있어 덮어쓰기를 중단합니다.')
        root = ET.fromstring(src.read(sheet_path(src, '코드')))
        countries, airports = set(), set()
        for c in root.iter(tag('c')):
            ref = c.get('r',''); v = value(c).strip().upper()
            if re.fullmatch('[A-Z]{3}', v):
                if re.fullmatch(r'B\d+', ref): countries.add(v)
                if re.fullmatch(r'C\d+', ref): airports.add(v)
        if not countries or not airports:
            raise ValueError('APIS 코드 시트의 국가/공항 코드 목록을 읽을 수 없습니다.')
        return countries, airports


# 명부 컬럼 순서를 APIS와 맞추고 빈 값 및 대소문자를 통일합니다.
def normalize(df):
    return df.reindex(columns=COLS).apply(lambda col: col.map(lambda v: clean(v).upper()))


# 필수값, 날짜, 여권번호, 국가/공항코드, FM/DDT, 중복 여부를 검사해 오류와 경고를 분리합니다.
def validate(df, countries, airports, today=None):
    today = today or date.today()
    errors, warnings = [], []
    if df.empty: errors.append('승무원 명부가 비어 있습니다.')
    for i, (_, row) in enumerate(df.iterrows(),1):
        # 오류 메시지에 해당 명부 행 번호를 붙입니다.
        def err(message): errors.append(f'{i}행: {message}')
        for col in COLS:
            if col.endswith('*') and not clean(row[col]): err(f'{col} 누락')
        for col in NAME_COLS:
            v = clean(row[col])
            if len(v)>30: err(f'{col} 최대 30자 초과')
            if any(ch.isdigit() or ord(ch)<32 or ch in '*,' for ch in v): err(f'{col} 이름에 숫자, 별표, 쉼표 또는 제어문자 포함')
        if not re.fullmatch('[A-Z0-9]{1,14}',clean(row['여권번호*'])): err('여권번호는 영문/숫자 1~14자리')
        for col in ('국적*','발급국가*'):
            if row[col] not in countries: err(f'{col} APIS 코드 목록에 없음')
        for col in ('탑승지*','도착지*'):
            if row[col] not in airports: err(f'{col} APIS 코드 목록에 없음')
        if row['탑승지*']==row['도착지*']: err('탑승지와 도착지가 같습니다')
        if row['구분*'] not in CATEGORY_OPTIONS: err('구분은 FM 또는 DDT')
        if row['성별*'] not in ('M','F','U','X'): err('성별 코드 오류')
        if row['여권종류*'] != 'P': err('여권종류는 P 고정')
        if not re.fullmatch('[A-Z0-9]{0,3}',clean(row['직책'])): err('직책은 영문/숫자 최대 3자리')
        parsed = {}
        for col in ('생년월일*','만료일자'):
            v = clean(row[col])
            if not v: continue
            try:
                if not re.fullmatch(r'\d{4}\.\d{2}\.\d{2}',v): raise ValueError()
                parsed[col] = datetime.strptime(v,'%Y.%m.%d').date()
            except ValueError: err(f'{col} 날짜 오류 (YYYY.MM.DD)')
        if parsed.get('생년월일*',today)>today: err('생년월일이 미래입니다')
        if '만료일자' in parsed and '생년월일*' in parsed and parsed['만료일자'] < parsed['생년월일*']: err('여권 만료일이 생년월일보다 이전입니다')
        if '만료일자' in parsed and parsed['만료일자'] < today: warnings.append(f'{i}행: 여권 만료 — 실제 운항일 및 여권 확인 필요')
        if not clean(row['만료일자']): warnings.append(f'{i}행: 여권 만료일 미입력')
        if not clean(row['First이름']): warnings.append(f'{i}행: First이름 공란 — 여권 대조 필요')
    if df['여권번호*'].duplicated().any(): errors.append('중복 여권번호 확인')
    return errors, warnings


# PDF, 양식, 편집 상태를 SHA-256으로 식별해 다른 파일의 데이터가 섞이지 않게 합니다.
def fingerprint(*parts):
    h=hashlib.sha256()
    for part in parts:
        data=part if isinstance(part,bytes) else str(part).encode('utf-8')
        h.update(len(data).to_bytes(8,'big')); h.update(data)
    return h.hexdigest()


# 자동 이름 추천의 검토 유형만 반환하여 복합 이름 참고 건수를 계산합니다.
def name_review_group(full_name):
    return name_recommendation(full_name)[2]


SOURCE_ID = '__gd_source_id'


# PDF 원본 승무원마다 고유 ID를 추가해 이름 수정 시 원래 행을 찾습니다.
def initial_editor_frame(df):
    frame = df.copy().reset_index(drop=True)
    frame[SOURCE_ID] = [f'source-{i}' for i in range(len(frame))]
    return frame



# 임의 행 추가를 막되 추출 실패 인원만큼 보정용 행을 준비합니다.
def fixed_editor_frame(result):
    """Preallocate only detected missing rows; the operator cannot add/delete rows."""
    frame = initial_editor_frame(result.df)
    missing = max(0, result.candidates - len(frame))
    if missing:
        rows = []
        for _ in range(missing):
            row = dict.fromkeys(COLS, '')
            row.update({'구분*': 'FM', '여권종류*': 'P',
                        '탑승지*': result.route[0], '도착지*': result.route[1],
                        SOURCE_ID: None})
            rows.append(row)
        frame = pd.concat([frame, pd.DataFrame(rows)], ignore_index=True)
    return frame


# 변경된 이름만 원본 ID로 찾아 반영하고 나머지 수동 편집 데이터는 보존합니다.
def merge_name_changes(frame, previous, current):
    """Apply changed name inputs to their original rows only, retaining other edits."""
    merged = frame.copy().reset_index(drop=True)
    for i, parts in current.items():
        if previous.get(i) == parts:
            continue
        mask = merged[SOURCE_ID].eq(f'source-{i}').fillna(False)
        merged.loc[mask, NAME_COLS] = list(parts)
    return merged


# FM/DDT 값만 병합하는 보조 함수입니다. 현재 표는 apply_grid_response를 통해 값을 반영합니다.
def merge_category_changes(frame, categories):
    """Apply explicit per-row choices without overwriting other crew fields."""
    merged = frame.copy().reset_index(drop=True)
    if len(categories) != len(merged) or any(v not in CATEGORY_OPTIONS for v in categories):
        raise ValueError('구분 선택값 또는 인원수 오류')
    merged['구분*'] = list(categories)
    return merged


# 표 셀 안에 네이티브 HTML select를 그립니다. 외부 스크립트는 사용하지 않습니다.
CATEGORY_RENDERER_JS = """class CategoryDropdown {
    init(params) {
        this.params = params;
        // 구분 셀 안에 브라우저 기본 드롭다운을 삽입합니다.
        this.select = document.createElement('select');
        this.select.setAttribute('aria-label', '승무원 구분 (FM / DDT)');
        this.select.title = 'FM / DDT 선택';
        Object.assign(this.select.style, {
            width: '100%', height: `${params.colDef.cellRendererParams.height}px`, border: '1px solid #b8cde2',
            borderRadius: '5px', background: '#eef5fc', color: '#244664',
            fontSize: `${params.colDef.cellRendererParams.fontSize}px`, fontWeight: '600', padding: '0 6px',
            cursor: 'pointer', boxSizing: 'border-box'
        });
        for (const value of params.colDef.cellRendererParams.options) {
            const option = document.createElement('option');
            option.value = value;
            option.textContent = value;
            this.select.appendChild(option);
        }
        this.select.value = params.value;
        // 드롭다운 클릭이 AG Grid의 셀 선택/편집 이벤트로 전파되지 않게 합니다.
        for (const event of ['mousedown', 'click', 'dblclick', 'touchstart', 'keydown']) {
            this.select.addEventListener(event, e => e.stopPropagation());
        }
        // 사용자가 FM/DDT를 선택하면 현재 행의 데이터 값을 변경합니다.
        this.select.addEventListener('change', e => {
            e.stopPropagation();
            this.params.node.setDataValue(this.params.column, this.select.value);
        });
    }
    getGui() { return this.select; }
    refresh(params) {
        this.params = params;
        this.select.value = params.value;
        return true;
    }
}"""
GRID_ID = '__gd_grid_row_id'


# AG Grid에 표시할 컬럼과 고유 행 ID를 생성하고 모든 값을 문자열로 정리합니다.
def grid_input(frame):
    # 고유 행 ID로 순서 변경 시에도 PDF 원본 행과의 연결을 유지합니다.
    data = frame.reset_index(drop=True)[COLS].copy()
    data = data.apply(lambda col: col.map(clean))
    data[GRID_ID] = [f'row-{i}' for i in range(len(data))]
    return data


# 표에서 반환된 행 ID와 값을 검증하고 편집 허용 컬럼만 원본 명부에 반영합니다.
def apply_grid_response(frame, returned, allow_names=False):
    """Keep original row order and immutable fields; reject malformed grid output."""
    if returned is None:
        return frame.copy()
    data = pd.DataFrame(returned)
    expected = grid_input(frame)
    if data.empty and expected.empty:
        return frame.copy()
    required = set(COLS) | {GRID_ID}
    if not required.issubset(data.columns) or len(data) != len(expected):
        raise ValueError('표의 행 또는 열 구성이 변경되었습니다.')
    if data[GRID_ID].duplicated().any() or set(data[GRID_ID]) != set(expected[GRID_ID]):
        raise ValueError('표의 승무원 행 ID가 일치하지 않습니다.')
    data = data.set_index(GRID_ID).loc[expected[GRID_ID]].reset_index(drop=True)
    merged = frame.copy().reset_index(drop=True)
    for col in COLS:
        if col == '직책' or (col in NAME_COLS and not allow_names):
            continue
        merged[col] = data[col].map(clean)
    if not merged['구분*'].isin(CATEGORY_OPTIONS).all():
        raise ValueError('구분은 FM 또는 DDT만 가능합니다.')
    return merged


# AG Grid 표의 열, 크기, 셀 편집 및 구분 드롭다운을 구성하고 변경값을 반환합니다.
def render_roster_grid(frame, doc_key, revision, allow_names=False):
    from st_aggrid import AgGrid, JsCode, DataReturnMode
    grid = grid_input(frame)
    column_defs = []
    for col in COLS:
        definition = {
            'field': col, 'headerName': col,
            'width': UI_TABLE_NAME_WIDTH_PX if col in NAME_COLS else UI_TABLE_OTHER_WIDTH_PX,
            'editable': col != '직책' and (col not in NAME_COLS or allow_names),
            'cellDataType': 'text', 'cellEditor': 'agTextCellEditor',
        }
        if col == '직책':
            definition['hide'] = True
        if col == '구분*':
            definition.update({
                'width': UI_CATEGORY_WIDTH_PX, 'minWidth': 94, 'pinned': 'left',
                'lockPinned': True, 'editable': False,
                'cellRenderer': JsCode(CATEGORY_RENDERER_JS),
                'cellRendererParams': {'options': list(CATEGORY_OPTIONS),
                    'height': UI_CATEGORY_HEIGHT_PX, 'fontSize': UI_CATEGORY_FONT_PX,
                    'suppressMouseEventHandling': JsCode('function(p) { return true; }')},
                'cellStyle': {'display': 'flex', 'alignItems': 'center', 'padding': '0 8px'},
            })
        column_defs.append(definition)
    column_defs.append({'field': GRID_ID, 'hide': True, 'editable': False})
    # 행 추가/삭제 기능 없이 기존 행의 허용된 셀만 수정하도록 구성합니다.
    grid_options = {
        'columnDefs': column_defs,
        'defaultColDef': {'sortable': False, 'filter': False, 'resizable': True,
                          'suppressMovable': True},
        'rowHeight': UI_TABLE_ROW_PX, 'headerHeight': UI_TABLE_HEADER_PX,
        'stopEditingWhenCellsLoseFocus': True,
        'suppressContextMenu': True,
        'getRowId': JsCode('function(p) { return p.data.__gd_grid_row_id; }'),
    }
    # 표 높이는 인원에 맞춰 늘리되 너무 길어지면 내부 스크롤을 사용합니다.
    table_height = min(UI_TABLE_MAX_PX, max(UI_TABLE_MIN_PX,
        len(grid) * UI_TABLE_ROW_PX + UI_TABLE_HEADER_PX + 22))
    # AG Grid는 별도 컴포넌트(iframe)이므로 Streamlit의 CSS 대신
    # custom_css로 표 내부의 글자와 간격을 변경합니다.
    grid_css = {
        '.ag-cell': {'font-size': f'{UI_TABLE_FONT_PX}px',
                     'line-height': f'{UI_TABLE_ROW_PX - 2}px'},
        '.ag-header-cell-text': {'font-size': f'{UI_TABLE_HEADER_FONT_PX}px',
                                 'font-weight': '600'},
        '.ag-header-cell': {'font-size': f'{UI_TABLE_HEADER_FONT_PX}px'},
        '.ag-cell input': {'font-size': f'{UI_TABLE_FONT_PX}px'},
    }
    # 셀 변경 이벤트가 발생하면 Python으로 수정된 표를 돌려보냅니다.
    response = AgGrid(grid, gridOptions=grid_options, height=table_height,
        key=f'gd_edit_grid_{doc_key}_{revision}', theme='streamlit',
        update_on=['cellValueChanged'], data_return_mode=DataReturnMode.AS_INPUT,
        allow_unsafe_jscode=True, enable_enterprise_modules=False,
        custom_css=grid_css)
    return apply_grid_response(frame, response['data'], allow_names)


# Streamlit 메인 화면을 생성합니다. 업로드, 명부, 이름 수정, 검증, 다운로드 흐름을 관리합니다.
def main():
    import streamlit as st
    st.set_page_config(page_title='에어맨 APIS GD SYSTEM', layout='wide', initial_sidebar_state='collapsed')
    st.title('에어맨 APIS GD SYSTEM')
    st.caption('V2.4 · Gendec → APIS')
    # Widget state is updated before rerun; keep the uploader key constant.
    compact_upload = st.session_state.get('gd_pdf_upload') is not None
    # ===== Streamlit 화면 CSS: 업로드, 요약 정보, 펼침 영역, 다운로드 버튼 =====
    css = """
    <style>
    /* 파일 업로드 제목과 드롭 영역 */
    [data-testid="stFileUploader"] [data-testid="stWidgetLabel"] p {
        font-size: @UPLOAD_TITLE@px !important;
        font-weight: 700;
    }
    [data-testid="stFileUploaderDropzone"] {
        min-height: @UPLOAD_HEIGHT@px;
        padding: @UPLOAD_PADDING@;
        box-sizing: border-box;
        border: @UPLOAD_BORDER@px dashed #8a9eb5;
        border-radius: 16px;
        display: flex;
        align-items: center;
        justify-content: center;
        flex-wrap: wrap;
        gap: @UPLOAD_GAP@px;
    }
    [data-testid="stFileUploaderDropzoneInstructions"] { flex-grow: 0; }
    [data-testid="stFileUploaderDropzone"] button {
        min-height: @UPLOAD_BUTTON_HEIGHT@px;
        min-width: @UPLOAD_BUTTON_WIDTH@px;
        padding: @UPLOAD_BUTTON_PADDING@;
        font-size: @UPLOAD_BUTTON_FONT@px !important;
        font-weight: 650;
        border-radius: 10px;
    }
    [data-testid="stFileUploaderDropzone"] button p,
    [data-testid="stFileUploaderDropzone"] button span {
        font-size: @UPLOAD_BUTTON_FONT@px;
    }
    [data-testid="stFileUploaderDropzone"] svg,
    [data-testid="stFileUploaderDropzone"] button svg {
        width: @UPLOAD_ICON@px !important;
        height: @UPLOAD_ICON@px !important;
        flex-shrink: 0;
    }
    [data-testid="stFileUploaderDropzone"] button [data-testid="stIconMaterial"],
    [data-testid="stFileUploaderDropzone"] button [class*="material-icons"] {
        font-size: @UPLOAD_ICON@px !important;
        line-height: 1;
    }
    /* 편명, 운항일 및 운항 요약 지표 */
    [data-testid="stMetricLabel"] p {
        font-size: @METRIC_LABEL@px !important;
        font-weight: 650;
    }
    [data-testid="stMetricValue"],
    [data-testid="stMetricValue"] > div {
        font-size: @FLIGHT_FONT@px !important;
        font-weight: 700;
    }
    /* 이름 수정 펼침 영역 */
    [data-testid="stExpander"] summary {
        min-height: @EXPANDER_HEIGHT@px;
        padding: 18px 22px;
        display: flex;
        align-items: center;
        box-sizing: border-box;
    }
    [data-testid="stExpander"] summary p,
    [data-testid="stExpander"] summary span {
        font-size: @EXPANDER_FONT@px !important;
        font-weight: 650;
    }
    [data-testid="stExpander"] summary svg { width: 26px; height: 26px; }
    /* 최종 확인/다운로드 버튼 */
    [data-testid="stDownloadButton"] button {
        width: 100%;
        min-height: @CONFIRM_HEIGHT@px;
        padding: 18px 22px;
        border-radius: 12px;
        font-size: @CONFIRM_FONT@px !important;
        font-weight: 700;
        white-space: normal;
    }
    [data-testid="stDownloadButton"] button:not(:disabled) {
        background-color: @CONFIRM_BG@ !important;
        color: @CONFIRM_TEXT@ !important;
        border: 1px solid @CONFIRM_BORDER@ !important;
    }
    [data-testid="stDownloadButton"] button:not(:disabled):hover,
    [data-testid="stDownloadButton"] button:not(:disabled):active {
        background-color: @CONFIRM_HOVER_BG@ !important;
        color: @CONFIRM_TEXT@ !important;
    }
    [data-testid="stDownloadButton"] button:focus-visible {
        outline: 2px solid @CONFIRM_BORDER@;
        outline-offset: 3px;
        box-shadow: none !important;
    }
    [data-testid="stDownloadButton"] button:not(:disabled) p,
    [data-testid="stDownloadButton"] button:not(:disabled) span {
        color: @CONFIRM_TEXT@ !important;
    }
    [data-testid="stDownloadButton"] button p,
    [data-testid="stDownloadButton"] button span {
        font-size: @CONFIRM_FONT@px !important;
        font-weight: 700;
        line-height: 1.4;
    }
    </style>
    """
    # CSS 자리표시자를 상단 UI 설정값으로 치환합니다.
    for token, value in {
        'UPLOAD_TITLE': UI_UPLOAD_COMPACT_TITLE_PX if compact_upload else UI_UPLOAD_TITLE_PX,
        'UPLOAD_HEIGHT': UI_UPLOAD_COMPACT_HEIGHT_PX if compact_upload else UI_UPLOAD_HEIGHT_PX,
        'UPLOAD_PADDING': '8px 16px' if compact_upload else '32px 24px',
        'UPLOAD_GAP': 8 if compact_upload else 18,
        'UPLOAD_BORDER': UI_UPLOAD_BORDER_PX,
        'UPLOAD_BUTTON_WIDTH': 100 if compact_upload else 170,
        'UPLOAD_BUTTON_PADDING': '4px 12px' if compact_upload else '12px 26px',
        'UPLOAD_BUTTON_HEIGHT': UI_UPLOAD_COMPACT_BUTTON_HEIGHT_PX if compact_upload else UI_UPLOAD_BUTTON_HEIGHT_PX,
        'UPLOAD_BUTTON_FONT': UI_UPLOAD_COMPACT_BUTTON_FONT_PX if compact_upload else UI_UPLOAD_BUTTON_FONT_PX,
        'UPLOAD_ICON': UI_UPLOAD_COMPACT_ICON_PX if compact_upload else UI_UPLOAD_ICON_PX,
        'METRIC_LABEL': UI_METRIC_LABEL_PX, 'FLIGHT_FONT': UI_FLIGHT_FONT_PX,
        'EXPANDER_HEIGHT': UI_EXPANDER_HEIGHT_PX, 'EXPANDER_FONT': UI_EXPANDER_FONT_PX,
        'CONFIRM_HEIGHT': UI_CONFIRM_HEIGHT_PX, 'CONFIRM_FONT': UI_CONFIRM_FONT_PX,
        'CONFIRM_BG': UI_CONFIRM_BG, 'CONFIRM_HOVER_BG': UI_CONFIRM_HOVER_BG,
        'CONFIRM_TEXT': UI_CONFIRM_TEXT, 'CONFIRM_BORDER': UI_CONFIRM_BORDER,
    }.items():
        css = css.replace(f'@{token}@', str(value))
    st.markdown(css, unsafe_allow_html=True)

    # 별도 네비게이션/사이드바 없이 PDF 업로드부터 시작합니다.
    upload_title_size = UI_UPLOAD_COMPACT_TITLE_PX if compact_upload else UI_UPLOAD_TITLE_PX
    st.markdown(f'<h2 style="font-size:{upload_title_size}px;font-weight:700;margin-bottom:4px;">Gendec PDF 업로드</h2>', unsafe_allow_html=True)
    pdf = st.file_uploader('Gendec PDF 업로드', type=['pdf'], label_visibility='collapsed', key='gd_pdf_upload')
    if pdf is None:
        for k in list(st.session_state.keys()):
            if k.startswith(('gd_name_', 'gd_edit_', 'gd_review_', 'gd_reconcile_', 'gd_category_')) or k in ('document_key', 'gd_extraction'):
                del st.session_state[k]
        return
    try:
        template = load_local_template()
        countries, airports = read_template_codes(template)
    except (OSError, ValueError, KeyError, StopIteration, zipfile.BadZipFile, ET.XMLSyntaxError):
        st.error('APIS 원본 양식을 APIS_GD.py 옆 APIS _매크로.xlsm 또는 APIS.xlsm으로 저장해 주세요. 원본 양식의 시트 및 VBA 구조도 확인하세요.')
        return
    pdf_data = pdf.getvalue()
    # FM by default; change category in the final editor only when necessary.
    doc_key = fingerprint(pdf_data, template, 'V2.4')
    # PDF 또는 원본 양식이 바뀌면 이전 문서의 편집 상태를 초기화합니다.
    if st.session_state.get('document_key') != doc_key:
        for k in list(st.session_state.keys()):
            if k.startswith(('gd_name_', 'gd_edit_', 'gd_review_', 'gd_reconcile_', 'gd_category_')):
                del st.session_state[k]
        st.session_state['document_key'] = doc_key
        try:
            st.session_state['gd_extraction'] = extract_pdf(pdf_data, 'FM')
        except Exception:
            st.session_state['gd_extraction'] = None
    result = st.session_state.get('gd_extraction')
    if result is None:
        st.error('PDF 읽기 실패. 원본 PDF를 확인하세요.')
        return
    for message in result.blockers:
        st.error(message)
    if result.blockers:
        return
    for message in result.unresolved:
        st.warning(message)
    df = result.df.copy()
    required_review = [i for i, full in enumerate(result.names) if name_review_group(full) == 'required']

    # Reserve the top table position, then render name inputs below it.
    st.subheader('1. 최종 승무원 명부')
    flight_col, date_col = st.columns(2)
    flight_col.metric('편명', result.flight or '미확인')
    date_col.metric('운항일', result.flight_date.strftime('%Y.%m.%d') if result.flight_date else '미확인')
    a, b, c = st.columns(3)
    a.metric('자동 추출', len(df))
    b.metric('운항 구간', ' → '.join(result.route))
    c.metric('복합 이름 등 확인 참고', len(required_review))
    st.caption('구분* 열의 ▼를 눌러 FM / DDT를 선택하세요. 이름 수정은 아래 펼침 영역에서 진행하세요. 직책과 여권 만료일은 저장 시 공란 처리됩니다.')
    roster_slot = st.container()

    st.subheader('2. 이름 수정 (선택 사항)')
    st.caption('위 명부의 이름이 맞으면 아래 영역을 열 필요 없이 최종 인원 확인을 진행하세요. '
               '자동 추천은 확정된 여권 정보가 아니므로 원본과 대조하세요.')
    selected = []
    with st.expander(f'이름 수정하기 ({len(result.names)}명) — 필요한 경우만 열기', expanded=False):
        st.caption('모든 승무원의 이름을 수정할 수 있습니다. 수정 내용은 위 명부에 자동 반영됩니다.')
        for i, full in enumerate(result.names):
            suggested, reason, group = name_recommendation(full)
            base = f'gd_name_{doc_key}_{i}'
            st.text(f'{i+1}번 · {clean_name(full)}')
            st.caption(reason)
            fields = st.columns(3)
            parts = tuple(' '.join(col.text_input(label, value=value,
                          key=f'{base}_field_{j}').upper().split())
                          for j, (col, label, value) in enumerate(zip(fields, ['Last Name','First Name','Middle Name'], suggested)))
            if name_words(full) != ' '.join(parts).split():
                st.warning('입력값과 PDF 원본의 이름이 다릅니다. 실제 여권을 확인하세요.')
            if not parts[0]:
                st.error('Last Name을 입력하세요.')
            if i < len(result.names) - 1:
                st.divider()
            selected.append((i, parts))

    # Render inside the reserved top container. Keep the editor input stable
    # between reruns. Rebase only when name values actually change, retaining
    # the previous editor output (including edits to other columns and recovery rows).
    # Streamlit 재실행 시 기존 표 편집값을 session_state에서 복원합니다.
    state_key = 'gd_edit_state_' + doc_key
    current_names = dict(selected)
    if state_key not in st.session_state:
        initial = fixed_editor_frame(result)
        base = merge_name_changes(initial, {}, current_names)
        st.session_state[state_key] = {
            'base': base, 'last': base.copy(), 'names': current_names, 'revision': 0
        }
    state = st.session_state[state_key]
    if state['names'] != current_names:
        state = {
            'base': merge_name_changes(state['last'], state['names'], current_names),
            'names': current_names, 'revision': state['revision'] + 1,
        }
        state['last'] = state['base'].copy()
    with roster_slot:
        try:
            raw = render_roster_grid(state['base'], doc_key, state['revision'],
                                     allow_names=bool(result.unresolved))
        except ImportError:
            st.error('표 안의 드롭다운을 사용하려면 터미널에서 python -m pip install streamlit-aggrid 를 실행하세요.')
            return
        except (ValueError, KeyError, TypeError):
            st.error('명부 표 동기화 오류입니다. PDF를 다시 업로드해 주세요.')
            return
    state['last'] = raw.copy()
    st.session_state[state_key] = state
    edited = normalize(raw)

    # Use the number of roster candidates detected in the GD instead of a manual count.
    # This is not an independently verified official total; the operator checks the PDF.
    # 감지된 GD 후보 행 수와 최종 명부를 비교합니다. 실제 인원 대조는 사용자가 수행합니다.
    expected = result.candidates
    errors, warnings = validate(edited, countries, airports)
    if not result.flight_date or not result.flight:
        errors.append('GD 운항일 또는 편명을 읽을 수 없어 파일명을 확정할 수 없습니다.')
    if len(edited) != expected:
        errors.append(f'GD 인식 인원 {expected}명과 명부 {len(edited)}명이 다릅니다. 원본을 확인하세요.')
    for i, parts in selected:
        matches = raw[raw[SOURCE_ID].eq(f'source-{i}').fillna(False)]
        if len(matches) != 1:
            errors.append(f'{i+1}번 원본 승무원 행을 찾을 수 없습니다. PDF를 다시 업로드하세요.')
        elif tuple(normalize(matches).iloc[0][NAME_COLS]) != parts:
            errors.append(f'{i+1}번 이름이 확인 영역과 다릅니다. 이름은 아래 확인 영역에서 수정하세요.')
    if any((r['탑승지*'], r['도착지*']) != result.route for _,r in edited.iterrows()):
        errors.append('명부 운항 구간과 PDF 구간이 다릅니다.')
    for e in errors:
        st.error(e)
    for w in warnings:
        st.warning(w)
    review_key = fingerprint(doc_key, edited.to_json(orient='split', force_ascii=False), expected, selected)
    needs_reconcile = bool(result.unresolved or expected != len(result.df))
    reconciled = not needs_reconcile or st.checkbox('자동 추출 누락/인원 차이를 원본과 대조하고 보정 행을 수정했습니다.', key='gd_reconcile_'+review_key)
    # 이름 수정 영역과 최종 다운로드 버튼 사이에 지정된 여백을 둡니다.
    st.markdown(f'<div aria-hidden="true" style="height:{UI_DOWNLOAD_GAP_PX}px;"></div>', unsafe_allow_html=True)
    # 최종 확인과 현재 명부의 XLSX 다운로드를 버튼 하나로 처리합니다.
    # 검증 오류가 있거나 누락 보정 확인이 끝나지 않으면 다운로드를 비활성화합니다.
    ready = not errors and reconciled
    data = b''
    filename = 'APIS.xlsx'
    if ready:
        try:
            data = export_apis(template, edited)
            filename = output_filename(result)
        except Exception:
            ready = False
            st.error('엑셀 생성 실패. 원본 양식과 명부를 확인하세요.')
    if not ready:
        st.info('데이터 오류를 해결한 뒤 최종 확인을 진행하세요.')
    st.download_button(
        f'GD의 인원은 {expected}명이며, 정보를 확인하였습니다.',
        data=data, file_name=filename,
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        type='secondary', use_container_width=True, disabled=not ready,
        key='gd_download_' + review_key,
    )
    if ready:
        # 파일명은 실제 다운로드와 동일하게 표시하고 안내 글자만 확대합니다.
        st.markdown(
            f'<div style="font-size:{UI_DOWNLOAD_NOTE_FONT_PX}px;line-height:1.6;'
            f'margin-top:4px;overflow-wrap:anywhere;">다운로드 파일: {escape(filename)}'
            ' · 버튼을 누르면 확인과 동시에 저장됩니다.</div>',
            unsafe_allow_html=True,
        )


# 별도 테스트 파일 없이 이름 추천, 데이터 검증, 표 동기화와 엑셀 출력 회귀 테스트를 실행합니다.
def self_test():
    """Run synthetic regression tests locally: python APIS_GD.py --self-test."""
    import unittest

    # 자동화 회귀 테스트 모음.
    class APISChecks(unittest.TestCase):
        # 테스트용 가상 승무원 명부를 준비합니다.
        def setUp(self):
            self.df = pd.DataFrame([
                ['FM', 'SANCHEZ ROJAS', 'VICTOR', '', 'ESP', '1986.03.18',
                 'M', 'CA', 'P', 'TEST1234', 'ESP', '2031.01.14', 'ICN', 'HAN']
            ], columns=COLS)

        # 테스트에서 고정된 날짜와 코드 목록으로 검증을 실행합니다.
        def check(self, df):
            return validate(normalize(df), {'ESP', 'USA'}, {'ICN', 'HAN'},
                            today=date(2026, 12, 8))

        # 테스트: 복합 성씨 분리 후보 확인.
        def test_sanchez_rojas(self):
            self.assertEqual(name_options('Sanchez Rojas Victor'), [
                ('SANCHEZ', 'ROJAS', 'VICTOR'),
                ('SANCHEZ', 'ROJAS VICTOR', ''),
                ('SANCHEZ ROJAS', 'VICTOR', '')])

        # 테스트: 쉼표/별표/복합 성씨 자동 추천 확인.
        def test_name_recommendations(self):
            cases = [
                ('SANCHEZ ROJAS VICTOR', ('SANCHEZ ROJAS','VICTOR','')),
                ('SANCHEZ ROJAS, VICTOR', ('SANCHEZ ROJAS','VICTOR','')),
                ('SANCHEZ ROJAS VICTOR *', ('SANCHEZ ROJAS','VICTOR','')),
                ('SANCHEZ ROJAS, VICTOR*', ('SANCHEZ ROJAS','VICTOR','')),
                ('PFLUCKER SICHERI ERIK AUGUSTO', ('PFLUCKER SICHERI','ERIK','AUGUSTO')),
                ('SMITH ROBERT WAYNE', ('SMITH','ROBERT','WAYNE')),
                ('GARCIA LOPEZ, JUAN CARLOS', ('GARCIA LOPEZ','JUAN','CARLOS')),
                ('VAN DER BERG JOHN', ('VAN DER BERG','JOHN','')),
                ("O'CONNOR JOHN", ("O'CONNOR",'JOHN','')),
                ('UNKNOWN SURNAME UNKNOWN GIVEN', ('UNKNOWN','SURNAME','UNKNOWN GIVEN')),
            ]
            for full, expected in cases:
                with self.subTest(full=full):
                    self.assertEqual(name_recommendation(full)[0], expected)
            self.assertEqual(len(name_words('SANCHEZ ROJAS VICTOR *')), 3)
            self.assertEqual(name_review_group('UNKNOWN SURNAME UNKNOWN GIVEN'), 'required')

        # 테스트: 쉼표가 포함된 PDF 행 추출 확인.
        def test_comma_row_parsing(self):
            line = '1 SANCHEZ ROJAS, VICTOR * FO TEST1234 03/18/1986 M USA 01/14/2031'
            m = ROW.match(line)
            self.assertIsNotNone(m)
            self.assertEqual(name_recommendation(m.group('name'))[0], ('SANCHEZ ROJAS','VICTOR',''))

        # 테스트: 다양한 복합 성씨 후보 확인.
        def test_other_compound_surnames(self):
            cases = [
                ('Van Der Berg John', ('VAN DER BERG', 'JOHN', '')),
                ('De La Cruz Miguel', ('DE LA CRUZ', 'MIGUEL', '')),
                ('Garcia Lopez Juan Carlos', ('GARCIA LOPEZ', 'JUAN', 'CARLOS')),
                ('Garcia Lopez Juan Carlos', ('GARCIA LOPEZ', 'JUAN CARLOS', '')),
                ('Anne-Marie Smith', ('ANNE-MARIE', 'SMITH', '')),
                ("O'Connor John", ("O'CONNOR", 'JOHN', '')),
            ]
            for full, expected in cases:
                with self.subTest(full=full, expected=expected):
                    self.assertIn(expected, name_options(full))

        # 테스트: 일반 3단어 이름 분리 확인.
        def test_standard_three_part_name(self):
            self.assertEqual(name_options('Gardner George Jesse')[0],
                             ('GARDNER', 'GEORGE', 'JESSE'))

        # 테스트: 2단어 및 단일 이름 처리 확인.
        def test_simple_and_single_word_names(self):
            self.assertEqual(name_options('Smith John'), [('SMITH', 'JOHN', '')])
            self.assertEqual(name_options('Cher'), [('CHER', '', '')])
            self.assertEqual(name_options(''), [('', '', '')])

        # 테스트: 공백 정리 및 이름 단어 보존 확인.
        def test_whitespace_and_token_preservation(self):
            for full in ('  Sanchez   Rojas Victor ', 'De La Cruz Miguel',
                         'Garcia Lopez Juan Carlos', "O'Connor John"):
                for option in name_options(full):
                    self.assertEqual(' '.join(filter(None, option)),
                                     ' '.join(full.upper().split()))
                self.assertEqual(len(set(name_options(full))), len(name_options(full)))

        # 테스트: 이름 검토 유형 분류 확인.
        def test_review_groups(self):
            self.assertEqual(name_review_group('Van Der Berg John'), 'required')
            self.assertEqual(name_review_group('Garcia Lopez Juan Carlos'), 'required')
            self.assertEqual(name_review_group('Sanchez Rojas Victor'), 'required')
            self.assertEqual(name_review_group('Gardner George Jesse'), 'optional')
            self.assertEqual(name_review_group('Smith John'), 'simple')
            self.assertEqual(name_review_group('Cher'), 'required')

        # 테스트: 정상 명부 검증 확인.
        def test_valid(self):
            self.assertEqual(self.check(self.df), ([], []))

        # 테스트: 잘못된 필드 차단 확인.
        def test_invalid(self):
            self.df.loc[0, ['여권번호*', '국적*', '생년월일*', '직책', '도착지*']] = [
                'X$', 'ZZZ', '2099.01.01', 'FOOO', 'XXX']
            errors, _ = self.check(self.df)
            for expected in ('여권번호', '국적*', '생년월일이 미래', '직책', '도착지*',
                             '여권 만료일이 생년월일보다 이전'):
                self.assertTrue(any(expected in e for e in errors), expected)

        # 테스트: FM/DDT 허용값 확인.
        def test_category_options(self):
            for category in CATEGORY_OPTIONS:
                self.df.loc[0, '구분*'] = category
                self.assertEqual(self.check(self.df), ([], []))
            self.df.loc[0, '구분*'] = 'OTHER'
            self.assertTrue(any('구분은 FM 또는 DDT' in e for e in self.check(self.df)[0]))

        # 테스트: 구분 변경 후 다른 편집값 유지 확인.
        def test_category_changes_preserve_other_edits(self):
            frame = initial_editor_frame(pd.concat([self.df, self.df], ignore_index=True))
            frame.loc[1, '여권번호*'] = 'MANUAL123'
            changed = merge_category_changes(frame, ['FM', 'DDT'])
            self.assertEqual(changed['구분*'].tolist(), ['FM', 'DDT'])
            self.assertTrue(frame.drop(columns='구분*').equals(changed.drop(columns='구분*')))
            renamed = merge_name_changes(changed, {}, {1: ('NEW LAST', 'FIRST', '')})
            self.assertEqual(renamed.loc[1, '구분*'], 'DDT')
            self.assertEqual(renamed.loc[1, '여권번호*'], 'MANUAL123')
            self.assertEqual(merge_category_changes(renamed, ['DDT', 'FM'])['구분*'].tolist(), ['DDT', 'FM'])
            with self.assertRaises(ValueError):
                merge_category_changes(frame, ['OTHER', 'FM'])
            with self.assertRaises(ValueError):
                merge_category_changes(frame, ['FM'])

        # 테스트: 누락 보정 행 생성 확인.
        def test_fixed_editor_recovery(self):
            result = Extraction(self.df, candidates=3, route=('ICN','HAN'))
            frame = fixed_editor_frame(result)
            self.assertEqual(len(frame), 3)
            self.assertEqual(frame['구분*'].tolist(), ['FM'] * 3)
            self.assertEqual(frame.loc[1, '여권종류*'], 'P')
            self.assertEqual(frame.loc[1, '탑승지*'], 'ICN')
            self.assertTrue(pd.isna(frame.loc[1, SOURCE_ID]))
            result.candidates = 1
            self.assertEqual(len(fixed_editor_frame(result)), 1)

        # 테스트: 중복 여권번호 검사 확인.
        def test_duplicate(self):
            errors, _ = self.check(pd.concat([self.df, self.df], ignore_index=True))
            self.assertIn('중복 여권번호 확인', errors)

        # 테스트: 여권 만료 경고 확인.
        def test_expiry_warning(self):
            self.df.loc[0, '만료일자'] = '2025.01.14'
            errors, warnings = self.check(self.df)
            self.assertFalse(errors)
            self.assertTrue(warnings)

        # 테스트: 이름 변경 후 다른 열 유지 확인.
        def test_name_edit_preserves_other_columns(self):
            initial = initial_editor_frame(self.df)
            initial.loc[0, '직책'] = 'FO'
            initial.loc[0, '여권번호*'] = 'NEW1234'
            initial.loc[0, 'Middle이름'] = 'EDITED'
            changed = merge_name_changes(initial, {0: ('SANCHEZ','ROJAS','VICTOR')},
                                         {0: ('SANCHEZ ROJAS','VICTOR','')})
            self.assertEqual(tuple(changed.loc[0, NAME_COLS]), ('SANCHEZ ROJAS','VICTOR',''))
            self.assertEqual(changed.loc[0, '직책'], 'FO')
            self.assertEqual(changed.loc[0, '여권번호*'], 'NEW1234')

        # 테스트: 다른 행 및 수동 보정 행 유지 확인.
        def test_name_edit_preserves_added_and_other_rows(self):
            frame = initial_editor_frame(pd.concat([self.df, self.df], ignore_index=True))
            frame.loc[1, 'Last이름*'] = 'MANUAL'
            added = frame.iloc[[0]].copy()
            added[SOURCE_ID] = None
            added['Last이름*'] = 'ADDED'
            frame = pd.concat([frame, added], ignore_index=True)
            before = {0: ('SANCHEZ','ROJAS','VICTOR'), 1: ('SANCHEZ','ROJAS','VICTOR')}
            after = {**before, 0: ('SANCHEZ ROJAS','VICTOR','')}
            changed = merge_name_changes(frame, before, after)
            self.assertEqual(changed['Last이름*'].tolist(), ['SANCHEZ ROJAS','MANUAL','ADDED'])
            self.assertNotIn(SOURCE_ID, normalize(changed).columns)

        # 테스트: 운항일/파일명 생성 확인.
        def test_flight_date_and_filename(self):
            self.assertEqual(extract_flight_date('Flight 5Y859 Date Dec/8/26'), date(2026,12,8))
            r = Extraction(self.df, flight='5Y859', route=('ICN','HAN'), flight_date=date(2026,12,8))
            self.assertEqual(output_filename(r), '20261208_5Y859_ICN-HAN.xlsx')

        # 테스트: 엑셀 3행 시작 및 서식/유효성 검사 확인.
        def test_export_starts_at_row_three(self):
            try:
                template = load_local_template()
            except FileNotFoundError:
                self.skipTest('APIS 원본 양식 필요')
            self.df.loc[0, '구분*'] = 'DDT'
            output = export_apis(template, self.df)
            with zipfile.ZipFile(io.BytesIO(output)) as z:
                self.assertIsNone(z.testzip())
                roster = ET.fromstring(z.read(sheet_path(z, '승무원명부_입력용')))
                cells = {c.get('r'): c for c in roster.iter(tag('c'))}
                # 테스트용 XLSX 셀에서 텍스트를 읽습니다.
                def val(ref):
                    c = cells.get(ref)
                    return ''.join(t.text or '' for t in c.iter(tag('t'))) if c is not None else ''
                self.assertEqual(val('A3'), 'DDT')
                self.assertEqual(val('B3'), 'SANCHEZ ROJAS')
                self.assertEqual(val('F3'), '860318')
                self.assertEqual(val('H3'), '')
                self.assertEqual(val('L3'), '')
                self.assertEqual(val('B4'), '')
                self.assertEqual(roster.find(tag('dimension')).get('ref'), 'A1:N3')
                self.assertEqual(val('A1'), '승무원정보')
                self.assertEqual(val('A2'), '구분*')
                self.assertEqual({m.get('ref') for m in roster.iter(tag('mergeCell'))}, {'A1:H1','I1:L1','M1:N1'})
                self.assertEqual([float(r.get('ht')) for r in roster.iter(tag('row'))], [EXCEL_GROUP_HEIGHT_PT, EXCEL_HEADER_HEIGHT_PT, EXCEL_DATA_HEIGHT_PT])
                for dv in roster.iter(tag('dataValidation')):
                    self.assertRegex(dv.get('sqref'), r'^[A-Z]+3:')
                for sqref in roster.iter('{http://schemas.microsoft.com/office/excel/2006/main}sqref'):
                    self.assertTrue(all(re.match(r'^[A-Z]+3:', ref) for ref in sqref.text.split()))
                style_root = ET.fromstring(z.read('xl/styles.xml'))
                fonts = style_root.find(tag('fonts')); xfs = style_root.find(tag('cellXfs'))
                for ref, size in [('A1', EXCEL_GROUP_FONT_PT), ('A2', EXCEL_HEADER_FONT_PT), ('B3', EXCEL_DATA_FONT_PT)]:
                    xf = xfs[int(cells[ref].get('s'))]
                    self.assertEqual(float(fonts[int(xf.get('fontId'))].find(tag('sz')).get('val')), size)

        # 테스트: 표 변경값 반영 및 이름 보호 확인.
        def test_inline_grid_category_and_other_edits(self):
            frame = initial_editor_frame(self.df)
            returned = grid_input(frame)
            returned.loc[0, '구분*'] = 'DDT'
            returned.loc[0, '여권번호*'] = 'NEW123'
            returned.loc[0, 'Last이름*'] = 'UNAUTHORIZED'
            output = apply_grid_response(frame, returned)
            self.assertEqual(output.loc[0, '구분*'], 'DDT')
            self.assertEqual(output.loc[0, '여권번호*'], 'NEW123')
            self.assertEqual(output.loc[0, 'Last이름*'], 'SANCHEZ ROJAS')
            self.assertEqual(output.loc[0, SOURCE_ID], 'source-0')
            changed = merge_name_changes(output, {}, {0: ('SANCHEZ', 'ROJAS', 'VICTOR')})
            self.assertEqual(changed.loc[0, '구분*'], 'DDT')
            self.assertEqual(changed.loc[0, '여권번호*'], 'NEW123')

        # 테스트: 표 행 ID와 잘못된 구분값 검사 확인.
        def test_inline_grid_row_ids_and_invalid_value(self):
            frame = initial_editor_frame(pd.concat([self.df, self.df], ignore_index=True))
            returned = grid_input(frame)
            returned.loc[1, '구분*'] = 'DDT'
            result = apply_grid_response(frame, returned.iloc[::-1])
            self.assertEqual(result['구분*'].tolist(), ['FM', 'DDT'])
            with self.assertRaises(ValueError):
                apply_grid_response(frame, returned.iloc[:1])
            returned.loc[0, '구분*'] = 'INVALID'
            with self.assertRaises(ValueError):
                apply_grid_response(frame, returned)

        # 테스트: 문서/편집 상태 식별값 변경 확인.
        def test_fingerprint_changes(self):
            self.assertNotEqual(fingerprint('doc', 'before'), fingerprint('doc', 'after'))

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(APISChecks)
    return unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful()


if __name__ == '__main__':
    if '--self-test' in sys.argv[1:]:
        raise SystemExit(0 if self_test() else 1)
    main()

