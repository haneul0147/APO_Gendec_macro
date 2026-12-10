"""APIS 국가 및 공항 코드 파일 로딩/캐시 (V3.1).

실행 위치(CWD)가 아니라 이 모듈이 속한 프로젝트를 기준으로 찾습니다.
원본 코드 목록이 없거나 손상된 경우 검증을 생략하지 않습니다.
"""
import re
from pathlib import Path
from functools import lru_cache

# utils/data_loader.py의 상위 프로젝트 폴더 아래 data/를 사용합니다.
DATA_DIR = Path(__file__).resolve().parents[1] / 'data'
CODE_FILES = ('country_codes.txt', 'airport_codes.txt')


class CodeListError(ValueError):
    """사용자 화면에 표시할 코드 목록 로딩 오류입니다."""


@lru_cache(maxsize=8)
def _read_code_list(path, modified_ns, size):
    """파일별 수정 시간/크기로 캐시를 갱신하고, 코드 형식을 검증합니다."""
    try:
        raw = path.read_bytes()
        # Windows 메모장의 UTF-8 BOM 및 UTF-16 BOM도 지원합니다.
        encoding = 'utf-16' if raw.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig'
        text = raw.decode(encoding)
    except UnicodeError as exc:
        raise CodeListError(f'{path.name}: 인코딩 오류. UTF-8로 다시 저장해 주세요.') from exc
    except OSError as exc:
        raise CodeListError(f'{path.name}: 파일 읽기 실패 ({type(exc).__name__}). 파일 접근 권한을 확인하세요.') from exc

    codes = text.split()
    if not codes:
        raise CodeListError(f'{path.name}: 파일이 비어 있습니다.')
    for index, code in enumerate(codes, 1):
        if not re.fullmatch(r'[A-Z]{3}', code):
            raise CodeListError(f'{path.name}: {index}번째 코드 형식 오류. 영문 대문자 3자리 코드만 허용합니다.')
    if len(codes) != len(set(codes)):
        raise CodeListError(f'{path.name}: 중복 코드가 있습니다. 원본 코드 목록으로 교체하세요.')
    return frozenset(codes)


def read_template_codes(data_dir=None):
    """기본 data 폴더의 국가/공항코드를 읽습니다. data_dir은 테스트용입니다."""
    folder = DATA_DIR if data_dir is None else Path(data_dir).resolve()
    if not folder.is_dir():
        raise CodeListError('data 폴더가 없습니다. APIS_GD.py와 같은 위치에 ZIP의 data 폴더를 복사하세요.')
    result = []
    for filename in CODE_FILES:
        path = folder / filename
        try:
            stat = path.stat()
            if not path.is_file():
                raise CodeListError(f'{filename}: 일반 파일이 아닙니다.')
        except FileNotFoundError as exc:
            double = folder / (filename + '.txt')
            hint = f' {double.name} 파일이 발견되었습니다. 중복 확장자를 확인하세요.' if double.is_file() else ''
            raise CodeListError(f'{filename}: 파일이 없습니다.{hint}') from exc
        except OSError as exc:
            raise CodeListError(f'{filename}: 파일 확인 실패 ({type(exc).__name__}).') from exc
        result.append(_read_code_list(path, stat.st_mtime_ns, stat.st_size))
    return tuple(result)


def read_alpha2_codes(data_dir=None):
    """ISO 3166 alpha-2 -> alpha-3 매핑을 로컬 파일에서 읽습니다.
    기존 APIS 3자리 목록은 변경하지 않고 최종 검증에도 계속 사용합니다.
    """
    folder = DATA_DIR if data_dir is None else Path(data_dir).resolve()
    path = folder / 'country_alpha2_to_alpha3.txt'
    try:
        stat = path.stat()
        return dict(_read_alpha2_map(path, stat.st_mtime_ns, stat.st_size))
    except OSError as exc:
        raise CodeListError(f'{path.name}: 파일을 읽을 수 없습니다. data 폴더를 확인하세요.') from exc


@lru_cache(maxsize=8)
def _read_alpha2_map(path, modified_ns, size):
    try:
        raw = path.read_bytes()
        encoding = 'utf-16' if raw.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig'
        text = raw.decode(encoding)
    except (OSError, UnicodeError) as exc:
        raise CodeListError(f'{path.name}: 읽기 또는 인코딩 오류') from exc
    mapping = {}
    for i, line in enumerate(text.splitlines(), 1):
        if not line.strip():
            continue
        tokens = line.split()
        if len(tokens) != 2 or not re.fullmatch(r'[A-Z]{2}', tokens[0]) or not re.fullmatch(r'[A-Z]{3}', tokens[1]) or tokens[0] in mapping:
            raise CodeListError(f'{path.name}: {i}행 형식 또는 중복 오류')
        mapping[tokens[0]] = tokens[1]
    if not mapping:
        raise CodeListError(f'{path.name}: 파일이 비어 있습니다.')
    return tuple(mapping.items())
