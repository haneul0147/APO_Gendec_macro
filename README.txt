AIRMAN APIS GD SYSTEM V3.3
=========================

1. 사용 방법
- 기존 APO_GD 폴더에 ZIP 내부 파일/폴더를 그대로 복사합니다. 기존 .git은 유지합니다.
- 기존 .gitignore 규칙은 필요에 맞게 병합하세요. 원본 PDF/엑셀/비밀번호 등 업무자료는 GitHub에 업로드하지 마세요.
- python -m pip install -r requirements.txt
- python APIS_GD.py --self-test
- python -m streamlit run APIS_GD.py --server.address 127.0.0.1 --browser.gatherUsageStats false
- http://localhost:8501 접속

2. 파일 구조
APIS_GD.py         실행 진입점 (UI는 utils/ui.py)
config.py          UI/엑셀 크기, 항공사 목록 및 로고 경로
parsers/atlas.py   ATLAS 기존 V2.8 추출기 (미세 날짜 공백 처리 유지)
parsers/cargolux.py CV/C8 공통 추출기 (DD/MM/YY)
parsers/silkway.py SILK WAY 7L 추출기 (DDMMMYY, 2자리 국가코드, 복수 여권)
parsers/common.py  공통 추출 결과 구조 및 파일명
parsers/__init__.py 항공사별 추출기 연결
utils/ui.py       카드 선택 및 Streamlit 화면/세션
utils/airline_registry.py  설정 기반 항공사 연결, 기본 선택, 카드 배치, 사전 검사
utils/name_parser.py 이름 추천 (ATLAS/ CARGOLUX)
utils/roster_grid.py AG Grid 및 편집 상태 관리
utils/validator.py APIS 유효성 검증
utils/excel_export.py 공식 APIS 구조로 XLSX 생성
utils/data_loader.py 국가/공항코드 로딩
utils/self_check.py 자체 회귀 테스트 (가상 데이터)
data/              기존 APIS 코드 스냅샷 및 ISO alpha-2 -> alpha-3 매핑 (별도 파일)
data/logos/        atlas.png, cargolux.png, silkway.png (추후 추가)

3. 현재 지원 범위
- ATLAS: 기존 V2.8 파싱 및 날짜 공백 보정.
- CARGOLUX: CV, C8 편명 보존. PIC는 이름 끝에서 제거. 대문자 성씨 + 혼합 대소문자 이름 우선. 전체 대문자이면 ATLAS 방식. 생년월일은 DD/MM/YY, 2자리 연도는 운항일 기준 가장 최근 가능한 연도 (실제 여권과 확인).
- CARGOLUX 샘플의 Pax는 공란이고 여권 만료일 컬럼이 없음. 다른 레이아웃, PAX 값이 있는 행, 스캔본, 다른 항공사의 GD는 검증되지 않았습니다.
- SILK WAY: 7L GD 샘플 기준 좌표 파싱. 직책 제거, 성/이름 좌표 분리, DDMMMYY 날짜. 2자리 국가코드 -> APIS 3자리. 복수 여권에서 S 시작이 유일한 경우만 자동 선택. 다른 레이아웃/스캔본 미검증.
- 원본 엑셀 불필요. 실제 데이터는 9행부터, 6~8행 공란. 화면 일반/환승 -> XLSX FM/DDT. 직책 및 만료일 공란 저장. 발급국가는 국적에서 가져오므로 여권 대조 필요.
- 브라우저 UI 및 APIS 실제 접수 여부는 로컬/실제 시스템에서 확인 필요.
- 항공사 변경 시 이전 업로드 및 편집 상태 초기화.

4. GitHub 업데이트 (로컬 테스트 후에만)
- git remote -v (APO_Gendec_macro 확인)
- git add APIS_GD.py config.py parsers/ utils/ requirements.txt README.txt .gitignore data/country_codes.txt data/airport_codes.txt data/country_alpha2_to_alpha3.txt data/logos/README.txt
- git status
- git diff --cached --stat
- git diff --cached (개인정보/인증정보가 없는지 확인)
- git commit -m "V3.3 Refactor airline configuration and dispatch"
- git push origin main
Streamlit 메인 경로는 APIS_GD.py 그대로 유지합니다.
외부 클라우드 사용에 대한 회사 승인 전에는 가상 데이터로만 테스트하세요.

5. V3.3 코드 목록 오류 해결
- data 폴더는 APIS_GD.py와 같은 폴더에 배치합니다.
- country_codes.txt 및 airport_codes.txt 파일은 ZIP에 포함됩니다.
- 실행 위치와 관계없이 실제 모듈 경로 기준으로 읽습니다.
- UTF-8 BOM 및 UTF-16 BOM을 지원합니다.
- 파일 누락, 중복 확장자, 잘못된 인코딩/코드 형식을 구분하여 표시합니다.
- 파일 검증에 실패하면 PDF 업로드 전 중단합니다.
- 진단: python APIS_GD.py --self-test

6. 2자리 국가코드 매핑
- data/country_alpha2_to_alpha3.txt: pycountry에 포함된 ISO 3166-1 데이터 249개로 생성한 스냅샷. 런타임 pycountry 설치 또는 외부 인터넷 연결은 필요하지 않습니다.
- 매핑한 3자리 코드는 기존 APIS 코드 목록으로 재검증합니다. 미등록 2자리 값은 임의 변환하지 않습니다.
- 출생연도 세기 및 발급국가(국적 기준)는 여권과 대조해야 합니다.
- 여권번호가 여러 개인데 S 시작 번호가 없거나 여러 개면 번호를 공란으로 두어 사용자가 수정하기 전 다운로드를 막습니다.

7. V3.3 항공사 추가 및 공통 UI 설정
- config.py의 APP_TITLE에서 제목을 변경합니다. 기본 제목은 사용자 요청에 나온 Airport Service Team APIS GD SYSTEM입니다.
- UI_CARDS_PER_ROW로 한 줄 최대 카드 수를 설정합니다. 항공사가 늘어나면 자동 줄바꿈합니다.
- 새 항공사: parsers/에 전용 Python 파일 작성 (PDF bytes, category를 받아 Extraction 반환), config.py AIRLINES에 label/codes/logo/parser/enabled 등록.
- parser 값은 parsers.모듈이름:함수이름 형식입니다. 예: parsers.atlas:extract_pdf. 함수 이름은 자유롭게 정할 수 있습니다.
- name_parser는 선택 사항입니다. 기본 이름 추천 함수를 사용하며 특수 규칙은 모듈:함수 경로로 지정합니다. 이름 함수는 (Last/First/Middle 튜플, 설명, 검토유형)을 반환합니다.
- preflight는 추가 참조 파일 검사 함수 경로의 튜플입니다. 기본은 비어 있습니다.
- has_passport_expiry=False는 원본 양식에 여권 만료일이 없을 때만 지정합니다. 미입력 반복 안내만 숨기며 실제 검증은 유지합니다.
- notes는 항공사별 안내 문구 튜플입니다. enabled=False는 개발 중 카드로 표시하고 실행을 막습니다.
- logo 파일은 data/logos/ 아래 저장하며 기존에 추가한 로고를 삭제하지 마세요.
- 기존 파서/엑셀 생성/검증 로직을 변경하지 않았습니다. 신규 항공사는 별도 샘플 검증 및 테스트 작성이 필요합니다.
- 사용자 PC에서 변경한 설정이 있으면 백업 후 config.py 및 utils/ui.py 변경점을 병합하세요.
