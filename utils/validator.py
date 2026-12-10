"""APIS 명부 필수값, 코드, 날짜, 여권번호 및 중복 검사."""
import re
from datetime import date, datetime
from config import COLS, NAME_COLS, CATEGORY_OPTIONS
from parsers.common import clean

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
        if row['구분*'] not in CATEGORY_OPTIONS: err('구분은 FM 또는 DDT (일반 또는 환승)')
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
