Gendec → APIS 로컬 변환기

1. VS Code에서 이 폴더 열기 (Python 3.10 이상 권장)
2. 터미널에서 실행:
   python -m venv .venv
   .venv\Scripts\python.exe -m pip install -r requirements.txt
   .venv\Scripts\python.exe -m streamlit run APIS_GD.py --server.address 127.0.0.1 --browser.gatherUsageStats false
3. 브라우저 http://localhost:8501 에서 PDF 및 APIS 원본 xlsm 업로드
4. 구분과 날짜 형식 선택, 원본 대조 및 수정 후 다운로드

주의: 원본 APIS 파일의 작성방법은 날짜 YYMMDD 형식을 요구합니다.
이름은 공백 기준, 직책은 PS 그대로, 발급국가는 NTLY로 가정합니다.
복합 성씨 및 실제 여권 발급국은 반드시 확인하세요.
승무원명부_입력용 A9:N 이후 기존 데이터는 결과 파일에서 교체됩니다.
GD 시트는 변경하지 않습니다. 기존 매크로를 다시 실행하면 명부가 덮어써질 수 있습니다.
첨부된 Atlas Air 텍스트 PDF로 테스트했습니다. 다른 양식 및 스캔 PDF는 미검증입니다.
Excel 프로그램 자체에서 매크로 실행 및 APIS 시스템 업로드는 테스트하지 않았습니다.
개인정보가 포함된 원본 PDF와 엑셀은 배포 ZIP에 포함하지 않았습니다.
