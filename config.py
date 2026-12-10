"""공통 컬럼, 화면 및 엑셀 크기, 항공사 카드 설정."""
from pathlib import Path

DATA_DIR = Path(__file__).resolve().parent / "data"
VERSION = "V3.3"
APP_TITLE = "Airport Service Team\nAPIS 엑셀화"
APP_PAGE_TITLE = "APIS GD SYSTEM"
UI_CARDS_PER_ROW = 3  # 한 줄에 표시할 최대 카드 수

COLS = ['구분*','Last이름*','First이름','Middle이름','국적*','생년월일*','성별*','직책','여권종류*','여권번호*','발급국가*','만료일자','탑승지*','도착지*']
NAME_COLS = COLS[1:4]
# 내부 데이터와 XLSX는 공식 코드, 화면의 선택 항목만 한글로 표시합니다.
CATEGORY_OPTIONS = ('FM', 'DDT')
CATEGORY_LABELS = {'FM': '일반', 'DDT': '환승'}
UI_CATEGORY_WIDTH_PX = 96  # 표 안의 일반 / 환승 드롭다운 열 너비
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
UI_UPLOAD_BUTTON_FONT_PX = 20   # Upload 글자 Airport 크기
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
UI_TABLE_ROW_PX = 40            # 웹 표 한 행 높이
UI_TABLE_MIN_PX = 120           # 웹 표 최소 높이
UI_TABLE_MAX_PX = 650           # 웹 표 최대 높이
UI_TABLE_NAME_WIDTH_PX = 140    # 웹 표 이름 열 너비
UI_TABLE_OTHER_WIDTH_PX = 100   # 웹 표 기타 열 너비

UI_TABLE_HEADER_PX = 40        # 웹 표 컬럼 제목 행 높이
UI_TABLE_FONT_PX = 14          # 웹 표 본문 글자 크기
UI_TABLE_HEADER_FONT_PX = 13   # 웹 표 컬럼 제목 글자 크기
UI_CATEGORY_FONT_PX = 13       # FM/DDT 드롭다운 글자 크기
UI_CATEGORY_HEIGHT_PX = 30     # FM/DDT 드롭다운 높이 (행 높이보다 작게)
UI_DOWNLOAD_NOTE_FONT_PX = 17  # 다운로드 파일명/안내 문구 글자 크기

# 열별 너비를 조정해 국적, 성별 등 짧은 값이 차지하는 공간을 줄입니다.
UI_COLUMN_WIDTHS = {
    '구분*': UI_CATEGORY_WIDTH_PX,
    'Last이름*': 150, 'First이름': 130, 'Middle이름': 130,
    '국적*': 65, '생년월일*': 110, '성별*': 65,
    '여권종류*': 85, '여권번호*': 120, '발급국가*': 90,
    '만료일자': 110, '탑승지*': 75, '도착지*': 75,
}

# 엑셀 파일 자체의 크기 설정. Streamlit 표 크기와는 별개입니다.
EXCEL_GROUP_HEIGHT_PT = 32     # 엑셀 4행 그룹 제목
EXCEL_HEADER_HEIGHT_PT = 34    # 엑셀 5행 컬럼 제목
EXCEL_DATA_HEIGHT_PT = 25      # 엑셀 승무원 행 높이
EXCEL_GROUP_FONT_PT = 15       # 엑셀 그룹 제목 글자 크기
EXCEL_HEADER_FONT_PT = 12      # 엑셀 컬럼 제목 글자 크기
EXCEL_DATA_FONT_PT = 12        # 엑셀 본문 글자 크기
EXCEL_WIDTHS = (9, 32, 25, 28, 12, 14, 10, 10, 13, 21, 14, 13, 12, 12)
FIRST_DATA_ROW = 9             # 공식 APIS 양식: 실제 승무원 데이터는 9행부터 처리

# 항공사 선택 카드. 이미지 파일은 선택 사항이며 없으면 문자 로고가 표시됩니다.
# 공통 기본값: 항공사에서 별도 지정하지 않으면 그대로 사용합니다.
AIRLINE_DEFAULTS = {
    'enabled': True,
    'name_parser': 'utils.name_parser:name_recommendation',
    'preflight': (),  # 추가 참조 파일 검증 함수 목록
    'has_passport_expiry': True,
    'notes': (),
}
# 항공사 추가 시 parser의 모듈:함수 이름과 아래 설정만 등록합니다.
# parser는 (PDF bytes, category)를 받아 parsers.common.Extraction을 반환해야 합니다.
AIRLINES = {
    'atlas': {
        'label': 'ATLAS AIR', 'codes': '5Y / Atlas Airline', 'logo': 'atlas.png',
        'parser': 'parsers.atlas:extract_pdf', 'enabled': True,
    },
    'cargolux': {
        'label': 'CARGOLUX', 'codes': 'CV,C8 / Cargolux Airline', 'logo': 'cargolux.png',
        'parser': 'parsers.cargolux:extract_cargolux', 'enabled': True,
        'name_parser': 'utils.name_parser:cargolux_name_recommendation',
        'has_passport_expiry': False,
        'notes': ('CARGOLUX GD에는 여권 만료일이 없어 공란으로 저장합니다. 발급국가는 국적 기준이며 실제 여권과 대조하세요.',),
    },
    'silkway': {
        'label': 'SILK WAY', 'codes': '7L / Silkway Airline', 'logo': 'silkway.png',
        'parser': 'parsers.silkway:extract_silkway', 'enabled': True,
        'preflight': ('utils.data_loader:read_alpha2_codes',),
        'has_passport_expiry': False,
        'notes': ('SILK WAY: 직책/만료일 공란, 2자리 국적을 APIS 3자리로 변환. 복수 여권은 S 시작 번호를 사용합니다. 실제 여권과 대조하세요.',),
    },
}
UI_CARD_LOGO_WIDTH_PX = 150   # 로고 최대 너비
UI_CARD_LOGO_HEIGHT_PX = 80   # 로고 최대 높이
UI_CARD_CODE_FONT_PX = 14     # 항공사 코드 글자 크기
UI_CARD_HEIGHT_PX = 190      # 카드 최소 높이

# 항공사 선택 버튼 색상
UI_CARD_SELECTED_BG = '#24518B'
UI_CARD_SELECTED_TEXT = '#FFFFFF'
UI_CARD_SELECTED_BORDER = '#1E4373'

# PDF 업로드 제목 문구
UI_UPLOAD_TITLE_TEXT = 'GenDec 업로드 해주세요'
UI_APP_TITLE_FONT_PX = 36

# 회사 로고 설정
UI_COMPANY_LOGO = 'airman.png'
UI_COMPANY_LOGO_WIDTH_PX = 180
UI_COMPANY_LOGO_HEIGHT_PX = 90