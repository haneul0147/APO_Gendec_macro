"""이름 분리 추천: ATLAS의 기존 규칙과 CARGOLUX 대소문자 규칙."""
import re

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




def strip_pic(full_name):
    """CARGOLUX 이름 끝의 PIC(기장 표시)만 제거. 성/이름 내부는 보존."""
    text = ' '.join(str(full_name).replace('*', '').split())
    return re.sub(r'(?i)(?:\s+|,\s*)\(?PIC\)?\s*$', '', text).strip()


def cargolux_name_recommendation(full_name):
    """대문자 성씨 접두부와 혼합 대소문자 given name을 먼저 판별합니다.
    이름 전체가 대문자이거나 형식이 모호하면 ATLAS 규칙을 적용합니다.
    """
    text = strip_pic(full_name)
    if ',' in text:
        return name_recommendation(text)
    words = text.split()
    # 예: CORREIA RODRIGUES Rodolfo -> 성 2단어, 이름 1단어.
    boundary = 0
    while boundary < len(words) and words[boundary].isupper():
        boundary += 1
    if 0 < boundary < len(words) and any(c.islower() for c in words[boundary]):
        # 주어진 이름이 여러 단어인 경우 기존 First/Middle 규칙을 유지합니다.
        parts = (' '.join(words[:boundary]).upper(), words[boundary].upper(),
                 ' '.join(words[boundary+1:]).upper())
        return parts, 'CARGOLUX 대소문자 경계 기반 추천 · 원본과 대조', 'required' if boundary > 1 or len(words) > 3 else ('optional' if len(words) == 3 else 'simple')
    return name_recommendation(text)


def recommendation_for(airline, full_name):
    # 항공사 이름을 직접 비교하지 않고 config.py의 이름 분석 함수를 사용합니다.
    from utils.airline_registry import airline_handler
    return airline_handler(airline, 'name_parser')(full_name)
