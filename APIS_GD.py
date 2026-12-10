"""APIS GD SYSTEM V3.4 — 항공사별 모듈을 연결하는 실행 파일.
실행: python -m streamlit run APIS_GD.py
자체 테스트: python APIS_GD.py --self-test
디자인 변경: config.py / 항공사 추출 변경: parsers/ / 공통 기능: utils/
"""
import sys

if __name__ == '__main__':
    if '--self-test' in sys.argv[1:]:
        from utils.self_check import self_test
        raise SystemExit(0 if self_test() else 1)
    from utils.ui import main
    main()
