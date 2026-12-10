"""config.py 항공사 설정을 읽어 공통 UI/추출 기능에 연결합니다.
설정은 개발자가 관리하는 로컬 소스입니다. 업로드 PDF로 함수 경로를 정하지 않습니다.
"""
from importlib import import_module
import config


class AirlineConfigError(ValueError):
    """항공사 설정 오류 (PDF 데이터 오류와 구분)."""


def airline_info(key):
    """항공사별 설정과 공통 기본값을 합칩니다."""
    if key not in config.AIRLINES:
        raise AirlineConfigError('등록되지 않은 항공사입니다.')
    info = {**config.AIRLINE_DEFAULTS, **config.AIRLINES[key]}
    for field in ('label', 'codes', 'logo'):
        if field not in info:
            raise AirlineConfigError(f'{key}: config.py에 {field} 설정이 없습니다.')
    return info


def default_airline(current=None):
    """현재 선택이 유효하면 유지; 아니면 첫 활성 항공사 선택."""
    keys = tuple(config.AIRLINES)
    if not keys:
        raise AirlineConfigError('config.py에 등록된 항공사가 없습니다.')
    enabled = [key for key in keys if airline_info(key)['enabled']]
    if current in enabled:
        return current
    return enabled[0] if enabled else keys[0]


def airline_rows(per_row):
    """카드 수를 항공사 목록 길이에 맞춰 자동으로 나눕니다."""
    if not isinstance(per_row, int) or per_row < 1:
        raise AirlineConfigError('UI_CARDS_PER_ROW는 양의 정수여야 합니다.')
    items = [(key, airline_info(key)) for key in config.AIRLINES]
    return [items[i:i + per_row] for i in range(0, len(items), per_row)]


def resolve_handler(path):
    """모듈:함수 형식의 설정을 실제 함수로 변환합니다 (지연 임포트)."""
    try:
        module, name = path.split(':', 1)
        handler = getattr(import_module(module), name)
        if not callable(handler):
            raise TypeError('not callable')
        return handler
    except (AttributeError, ImportError, ValueError, TypeError) as exc:
        raise AirlineConfigError(f'config.py 함수 연결 오류: {path!r}') from exc


def airline_handler(key, field):
    info = airline_info(key)
    if not info['enabled']:
        raise AirlineConfigError(f"{info['label']} 항공사는 현재 지원하지 않습니다.")
    return resolve_handler(info.get(field))


def prepare_airline(key):
    """PDF 업로드 전에 함수 연결 및 항공사별 추가 참조 파일을 검사합니다."""
    info = airline_info(key)
    airline_handler(key, 'parser')
    airline_handler(key, 'name_parser')
    for check in info['preflight']:
        resolve_handler(check)()


def visible_warnings(key, warnings):
    """원본 양식에 만료일 열이 없을 때만 반복 경고를 숨깁니다."""
    info = airline_info(key)
    return [w for w in warnings if info['has_passport_expiry'] or '여권 만료일 미입력' not in w]
