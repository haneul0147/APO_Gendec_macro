"""공식 APIS 구조의 XLSX 생성: 9행부터, FM/DDT, YYMMDD."""
import io
import posixpath
from datetime import datetime
from lxml import etree as ET
from config import (COLS, FIRST_DATA_ROW, EXCEL_GROUP_HEIGHT_PT, EXCEL_HEADER_HEIGHT_PT,
                    EXCEL_DATA_HEIGHT_PT, EXCEL_GROUP_FONT_PT, EXCEL_HEADER_FONT_PT,
                    EXCEL_DATA_FONT_PT, EXCEL_WIDTHS)
from utils.data_loader import read_template_codes
from utils.validator import normalize, validate

APIS_NOTICE = '\n  1. 이 문구는 삭제하지 마십시오. (데이터는 9행부터 처리됩니다.)\n  2. 샘플데이터 입니다. (6~8행)\n  3. * 표시가 있는 항목은 필수 입력 항목입니다. \n  4. 작성방법 시트에 작성방법이 서술되어있으니 참고하여 작성 하시기 바랍니다.\n'
APIS_GUIDE_ROWS = [('연번', '항목명', '형식', '자리수', '항목내용 및 작성방법'),
 ('1', '구분', '문자', '-', 'ㅇ일반 : FM, 통과/환승 : DDT'),
 ('2', 'Last이름', '문자', '30', 'ㅇLAST이름 입력'),
 ('3', 'First이름', '문자', '30', 'ㅇFIRST이름 입력'),
 ('4', 'Middle이름', '문자', '30', 'ㅇMIDDLE이름 입력'),
 ('5', '국적', '문자', '3', 'ㅇ국가코드3자리 영문 대문자로 입력 (ISO 3166)'),
 ('6', '생년월일', '숫자', '6', 'ㅇ YYMMDD : "-" 등은 입력시 생략하고 숫자만 입력'),
 ('7', '성별', '문자', '-', 'ㅇ남자 : M, 여자 : F, 불특정 : X, 비공개 : U'),
 ('8', '직책', '문자', '3', 'ㅇ승무원 직책 입력'),
 ('9',
  '여권종류',
  '문자',
  '-',
  'ㅇ여권 : P, 비자 : V, Identity Card : A · C · I , 미군 : M, 승무원번호 : L, \n'
  '  Facilitation document : F, 재입국 또는 난민 허가증 : T, 기타 : Z'),
 ('10', '여권번호', '문자+숫자', '14', 'ㅇ여권번호 입력'),
 ('11', '발급국가', '문자', '3', 'ㅇ국가코드3자리 영문 대문자로 입력 (ISO 3166)'),
 ('12', '만료일자', '숫자', '6', 'ㅇYYMMDD : "-" 등은 입력시 생략하고 숫자만 입력'),
 ('13', '탑승지', '문자', '3', 'ㅇ공항코드 3자리 영문 대문자로 입력\n   ATA/IATA airport/city code'),
 ('14', '도착지', '문자', '3', 'ㅇ공항코드 3자리 영문 대문자로 입력\n   ATA/IATA airport/city code')]
APIS_CODE_ROWS = [(1, 'FM'), (2, 'DDT'), (4, 'M'), (5, 'F'), (6, 'U'), (7, 'X'), (8, 'P'), (9, 'V'), (10, 'A'), (11, 'C'), (12, 'I'), (13, 'M'), (14, 'L'), (15, 'F'), (16, 'T'), (17, 'Z')]

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def tag(name): return '{'+NS+'}'+name

# 검증된 명부를 메모리에서 새 XLSX로 생성합니다. 원본 매크로/양식이 필요 없습니다.
def export_apis(df, date_format='%y%m%d'):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.workbook.defined_name import DefinedName

    df = normalize(df)
    countries, airports = read_template_codes()
    errors, _ = validate(df, countries, airports)
    if errors:
        raise ValueError('유효하지 않은 명부')
    if date_format != '%y%m%d':
        raise ValueError('APIS 날짜 형식은 YYMMDD 고정')

    # 공식 APIS 양식의 행 구조를 재생성합니다. 원본 파일, 예시 개인정보, 매크로는 필요 없습니다.
    wb = Workbook()
    ws = wb.active
    ws.title = '승무원명부_입력용'
    # 공식 작성방법 시트 복원: 제출 양식과 동일한 시트 이름과 항목 순서.
    guide = wb.create_sheet('작성방법')
    for guide_row in APIS_GUIDE_ROWS:
        guide.append(guide_row)
    for col, width in zip('ABCDE', (10, 20, 15, 12, 85)):
        guide.column_dimensions[col].width = width
    for row in guide.iter_rows():
        for c in row:
            c.font = Font(name='맑은 고딕', size=11, bold=c.row == 1)
            c.alignment = Alignment(vertical='center', wrap_text=True)
            if c.row == 1:
                c.fill = PatternFill('solid', fgColor='A9C8E7')
        guide.row_dimensions[row[0].row].height = 48 if row[0].row == 10 else 32
    codes = wb.create_sheet('코드')
    for row, value in APIS_CODE_ROWS:
        codes.cell(row, 1, value)
    for row, value in enumerate(sorted(countries), 1):
        codes.cell(row, 2, value)
    for row, value in enumerate(sorted(airports), 1):
        codes.cell(row, 3, value)
    codes.sheet_state = 'hidden'
    # 엑셀 드롭다운에서 다른 시트의 허용 코드 목록을 참조할 수 있도록 이름 범위를 등록합니다.
    for name, col, count in [('APIS_COUNTRIES','B',len(countries)), ('APIS_AIRPORTS','C',len(airports))]:
        wb.defined_names.add(DefinedName(name, attr_text=f"'코드'!${col}$1:${col}${count}"))

    # 1~3행 안내문 / 4행 그룹 제목 / 5행 컬럼 제목 / 6~8행 예약 공란 / 9행부터 데이터.
    edge = Side(style='thin', color='909090')
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.merge_cells('A1:N3')
    notice = ws['A1']
    notice.value = APIS_NOTICE
    notice.font = Font(name='맑은 고딕', size=11)
    notice.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    notice.fill = PatternFill('solid', fgColor='E7E6E6')
    for r in (1, 2, 3):
        ws.row_dimensions[r].height = 32
    for i in range(1, 15):
        c = ws.cell(4, i)
        c.fill = PatternFill('solid', fgColor='A9C8E7')
        c.border = border
        c.font = Font(name='맑은 고딕', size=EXCEL_GROUP_FONT_PT, bold=True)
        c.alignment = center
        c = ws.cell(5, i, COLS[i-1])
        c.fill = PatternFill('solid', fgColor='E4E8ED')
        c.border = border
        c.font = Font(name='맑은 고딕', size=EXCEL_HEADER_FONT_PT, bold=True)
        c.alignment = center
        ws.column_dimensions[get_column_letter(i)].width = EXCEL_WIDTHS[i-1]
    for area, title in [('A4:H4','승무원정보'), ('I4:L4','여권정보'), ('M4:N4','탑승정보')]:
        ws.merge_cells(area)
        c = ws[area.split(':')[0]]
        c.value = title
    ws.row_dimensions[4].height = EXCEL_GROUP_HEIGHT_PT
    ws.row_dimensions[5].height = EXCEL_HEADER_HEIGHT_PT
    # 공식 예시 행 위치는 확보하되, 기존 요청에 따라 예시 승무원 정보는 넣지 않습니다.
    for reserved_row in range(6, FIRST_DATA_ROW):
        ws.row_dimensions[reserved_row].height = EXCEL_DATA_HEIGHT_PT
    for row_no, record in enumerate(df.itertuples(index=False, name=None), FIRST_DATA_ROW):
        ws.row_dimensions[row_no].height = EXCEL_DATA_HEIGHT_PT
        for col_no, value in enumerate(record, 1):
            # 직책(H열), 만료일(L열)은 위치만 유지하며 실제 값은 공란.
            if col_no in (8, 12):
                value = ''
            elif col_no == 6 and value:
                value = datetime.strptime(value, '%Y.%m.%d').strftime(date_format)
            c = ws.cell(row_no, col_no)
            c.number_format = '@'  # 여권번호 및 생년월일의 앞자리 0 보존
            if value:
                c.value = str(value)
                c.data_type = 's'  # 사용자 입력이 수식으로 실행되지 않도록 문자열로 저장
            c.font = Font(name='맑은 고딕', size=EXCEL_DATA_FONT_PT)
            c.alignment = Alignment(horizontal='left' if col_no in (2,3,4) else 'center', vertical='center')

    # 기존 APIS의 주요 입력 제한을 재구성합니다. 9행부터 적용합니다.
    def add_validation(col, kind, first, second=None, allow_blank=True):
        dv = DataValidation(type=kind, operator='between' if kind=='textLength' else None,
                            formula1=first, formula2=second, allow_blank=allow_blank,
                            showErrorMessage=True, errorTitle='APIS 입력 오류', error='허용된 형식/코드를 확인하세요.')
        ws.add_data_validation(dv)
        dv.add(f'{col}{FIRST_DATA_ROW}:{col}1048576')
    for col in ('B','C','D'):
        add_validation(col, 'textLength', '0', '30')
    for col in ('F','L'):
        add_validation(col, 'textLength', '6', '6')
    add_validation('J', 'textLength', '1', '14')
    add_validation('A', 'list', '"FM,DDT"', allow_blank=False)
    add_validation('G', 'list', '"M,F,U,X"', allow_blank=False)
    add_validation('I', 'list', '"P"', allow_blank=False)
    for col in ('E','K'):
        add_validation(col, 'list', 'APIS_COUNTRIES', allow_blank=False)
    for col in ('M','N'):
        add_validation(col, 'list', 'APIS_AIRPORTS', allow_blank=False)
    out = io.BytesIO()
    wb.save(out)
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
