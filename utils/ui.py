"""Streamlit UI: 카드 선택, 업로드, 명부, 이름 수정, 검증, 다운로드."""
from html import escape
from utils.error_handling import classify_pdf_error, report_unexpected, show_error
import config
import base64
from functools import lru_cache
from parsers import extract_for
from parsers.common import Extraction, output_filename
from utils.data_loader import DATA_DIR as CODE_DATA_DIR, CodeListError, read_template_codes
from utils.name_parser import recommendation_for, name_words
from utils.airline_registry import (AirlineConfigError, airline_info, default_airline,
                                   airline_rows, prepare_airline, visible_warnings)
from utils.validator import normalize, validate
from utils.excel_export import export_apis
from utils.roster_grid import (SOURCE_ID, fingerprint, fixed_editor_frame, merge_name_changes, render_roster_grid)


def select_airline(st, airline):
    """항공사를 변경하면 이전 PDF와 편집값을 재사용하지 않습니다."""
    if st.session_state.get('selected_airline') == airline:
        return
    st.session_state['selected_airline'] = airline
    st.session_state['airline_generation'] = st.session_state.get('airline_generation', 0) + 1
    for key in list(st.session_state.keys()):
        if key.startswith(('gd_',)) or key == 'document_key':
            del st.session_state[key]


@lru_cache(maxsize=32)
def load_logo_base64(path, modified_ns, size):
    """공통 로고만 캐싱합니다. 파일 수정 시간/크기가 바뀌면 다시 읽습니다."""
    return base64.b64encode(path.read_bytes()).decode('ascii')


def logo_html(path, label, width, height):
    """PNG 로고를 비율 유지하여 표시하고, 읽기 실패 시 회사명을 사용합니다."""
    fallback = f'<strong>{escape(label)}</strong>'
    try:
        if not path.is_file():
            return fallback
        stat = path.stat()
        encoded = load_logo_base64(path, stat.st_mtime_ns, stat.st_size)
    except OSError:
        return fallback
    return (f'<img alt="{escape(label, quote=True)}" src="data:image/png;base64,{encoded}" '
            f'style="width:100%;max-width:{width}px;height:{height}px;object-fit:contain;">')


def configure_page(st):
    """Streamlit 페이지를 설정합니다. UI 출력 전에 호출합니다."""
    st.set_page_config(page_title=config.APP_PAGE_TITLE, layout='wide', initial_sidebar_state='collapsed')


def render_header(st):
    """회사 로고는 왼쪽, 제목/버전은 중앙에 배치합니다."""
    left, center, _ = st.columns([1, 4, 1])
    with left:
        path = config.DATA_DIR / 'logos' / config.UI_COMPANY_LOGO
        if path.is_file():
            st.markdown(logo_html(path, 'AIRMAN', config.UI_COMPANY_LOGO_WIDTH_PX,
                                  config.UI_COMPANY_LOGO_HEIGHT_PX), unsafe_allow_html=True)
    with center:
        st.markdown(f'<h1 style="text-align:center;font-size:{config.UI_APP_TITLE_FONT_PX}px;'
                    f'font-weight:750;">{escape(config.APP_TITLE).replace(chr(10), '<br>')}</h1>', unsafe_allow_html=True)
        st.markdown(f'<div style="text-align:right;font-size:11px;color:#999999;opacity:0.6;">'
                    f'{escape(config.VERSION)} · tranfer Gendec </div>', unsafe_allow_html=True)


def render_airline_cards(st):
    """설정에 등록된 항공사 수에 맞춰 카드를 배치합니다. 로고는 선택 사항."""
    active = default_airline(st.session_state.get('selected_airline'))
    select_airline(st, active)
    st.markdown(f"""<style>
    [class*="st-key-airline_card_"] {{min-height:{config.UI_CARD_HEIGHT_PX}px;}}
    [class*="st-key-airline_card_"] [data-testid="stImage"] {{display:flex;justify-content:center;}}
    [class*="st-key-airline_card_"] [data-testid="stButton"] button {{min-height:46px;font-weight:650;}}
    [class*="st-key-airline_card_"] button[kind="primary"] {{background:{config.UI_CARD_SELECTED_BG};color:{config.UI_CARD_SELECTED_TEXT};border:1px solid {config.UI_CARD_SELECTED_BORDER};}}
    </style>""", unsafe_allow_html=True)
    st.subheader('항공사 선택')
    for row in airline_rows(config.UI_CARDS_PER_ROW):
        for column, (key, info) in zip(st.columns(config.UI_CARDS_PER_ROW), row):
            with column:
                # container key는 최신 Streamlit에서 CSS 범위를 지정하기 위해 사용합니다.
                # 구버전에서도 동작하도록 key 없는 container로 대체합니다.
                try:
                    card = st.container(border=True, key=f'airline_card_{key}')
                except TypeError:
                    card = st.container(border=True)
                with card:
                    logo = config.DATA_DIR / 'logos' / info['logo']
                    logo_content = logo_html(logo, info['label'], config.UI_CARD_LOGO_WIDTH_PX,
                                             config.UI_CARD_LOGO_HEIGHT_PX)
                    st.markdown(
                        f'<div style="height:{config.UI_CARD_LOGO_HEIGHT_PX}px;display:flex;'
                        f'align-items:center;justify-content:center;font-size:21px;">'
                        f'{logo_content}</div>', unsafe_allow_html=True)
                    st.markdown(
                        f'<div style="text-align:center;font-size:{config.UI_CARD_CODE_FONT_PX}px;'
                        f'opacity:0.7;">{escape(info["codes"])}</div>', unsafe_allow_html=True)
                    label = ('✓ 선택됨 · ' if key == active else '') + info['label']
                    st.button(label, key=f'airline_select_{key}', use_container_width=True,
                              disabled=not info['enabled'], type='primary' if key == active else 'secondary',
                              on_click=select_airline, args=(st, key))
                    if not info['enabled']:
                        st.caption('개발 예정')
    return active


def prepare_workspace(st):
    """선택한 항공사 및 필수 참조 파일을 확인합니다."""
    try:
        airline = render_airline_cards(st)
        info = airline_info(airline)
    except AirlineConfigError as exc:
        st.error(f'항공사 설정 오류: {exc}')
        return None
    if not info['enabled']:
        st.info(f"{info['label']} 항공사는 현재 개발 중입니다.")
        return None
    # PDF 업로드 전에 참조 파일을 확인합니다. 누락 시 업로드/다운로드를 막고 원인을 안내합니다.
    try:
        countries, airports = read_template_codes()
        prepare_airline(airline)  # 설정에 등록된 추가 참조 파일 검사
    except CodeListError as exc:
        st.error(f'APIS 코드 목록 오류: {exc}')
        st.caption('프로그램이 실제로 검색하는 data 폴더:')
        st.code(str(CODE_DATA_DIR), language=None)
        st.info(f'{config.VERSION} ZIP의 data 폴더를 APIS_GD.py 옆에 복사하고 파일명을 확인한 뒤 다시 실행하세요.')
        return None
    except AirlineConfigError as exc:
        st.error(f'항공사 설정 오류: {exc}')
        return None
    return airline, info, countries, airports


def apply_page_css(st, compact_upload):
    """업로드 상태에 맞춰 공통 CSS를 적용합니다."""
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
        'UPLOAD_TITLE': config.UI_UPLOAD_COMPACT_TITLE_PX if compact_upload else config.UI_UPLOAD_TITLE_PX,
        'UPLOAD_HEIGHT': config.UI_UPLOAD_COMPACT_HEIGHT_PX if compact_upload else config.UI_UPLOAD_HEIGHT_PX,
        'UPLOAD_PADDING': '8px 16px' if compact_upload else '32px 24px',
        'UPLOAD_GAP': 8 if compact_upload else 18,
        'UPLOAD_BORDER': config.UI_UPLOAD_BORDER_PX,
        'UPLOAD_BUTTON_WIDTH': 100 if compact_upload else 170,
        'UPLOAD_BUTTON_PADDING': '4px 12px' if compact_upload else '12px 26px',
        'UPLOAD_BUTTON_HEIGHT': config.UI_UPLOAD_COMPACT_BUTTON_HEIGHT_PX if compact_upload else config.UI_UPLOAD_BUTTON_HEIGHT_PX,
        'UPLOAD_BUTTON_FONT': config.UI_UPLOAD_COMPACT_BUTTON_FONT_PX if compact_upload else config.UI_UPLOAD_BUTTON_FONT_PX,
        'UPLOAD_ICON': config.UI_UPLOAD_COMPACT_ICON_PX if compact_upload else config.UI_UPLOAD_ICON_PX,
        'METRIC_LABEL': config.UI_METRIC_LABEL_PX, 'FLIGHT_FONT': config.UI_FLIGHT_FONT_PX,
        'EXPANDER_HEIGHT': config.UI_EXPANDER_HEIGHT_PX, 'EXPANDER_FONT': config.UI_EXPANDER_FONT_PX,
        'CONFIRM_HEIGHT': config.UI_CONFIRM_HEIGHT_PX, 'CONFIRM_FONT': config.UI_CONFIRM_FONT_PX,
        'CONFIRM_BG': config.UI_CONFIRM_BG, 'CONFIRM_HOVER_BG': config.UI_CONFIRM_HOVER_BG,
        'CONFIRM_TEXT': config.UI_CONFIRM_TEXT, 'CONFIRM_BORDER': config.UI_CONFIRM_BORDER,
    }.items():
        css = css.replace(f'@{token}@', str(value))
    st.markdown(css, unsafe_allow_html=True)


# PDF 편집 상태만 제거합니다. 현재 항공사와 업로더 자체는 유지합니다.
EDIT_PREFIXES = ('gd_name_', 'gd_edit_', 'gd_review_', 'gd_reconcile_', 'gd_category_', 'gd_download_')


def clear_document_state(state):
    """PDF 변경/삭제 때 이전 명부, 추출 결과 및 오류를 제거합니다."""
    for key in list(state.keys()):
        if key.startswith(EDIT_PREFIXES) or key in ('document_key', 'gd_extraction', 'gd_pdf_error'):
            del state[key]


def render_upload(st, airline, info):
    """PDF 업로드 화면과 축소/확대 CSS를 표시합니다."""
    upload_key = f'gd_pdf_upload_{airline}_{st.session_state.get("airline_generation", 0)}'
    compact = st.session_state.get(upload_key) is not None
    apply_page_css(st, compact)
    size = config.UI_UPLOAD_COMPACT_TITLE_PX if compact else config.UI_UPLOAD_TITLE_PX
    st.markdown(f'<h2 style="font-size:{size}px;font-weight:700;margin-bottom:4px;">'
                f'{escape(info["label"])} · {escape(config.UI_UPLOAD_TITLE_TEXT)}</h2>',
                unsafe_allow_html=True)
    pdf = st.file_uploader(config.UI_UPLOAD_TITLE_TEXT, type=['pdf'],
                           label_visibility='collapsed', key=upload_key)
    if pdf is None:
        clear_document_state(st.session_state)
    return pdf


def retry_pdf(state):
    """버튼 클릭 시 실패 상태만 지워 같은 PDF를 다음 rerun에서 다시 읽습니다."""
    if state.get('gd_extraction') is None:
        clear_document_state(state)


def process_pdf(st, airline, pdf):
    """새 문서만 추출하고 결과는 사용자 세션에만 보관합니다."""
    pdf_data = pdf.getvalue()
    doc_key = fingerprint(pdf_data, config.VERSION, airline)
    state = st.session_state
    if state.get('document_key') != doc_key:
        clear_document_state(state)
        state['document_key'] = doc_key
        try:
            result = extract_for(airline, pdf_data, 'FM')
            if not isinstance(result, Extraction):
                raise TypeError('Invalid parser result')
            state['gd_extraction'] = result
        except Exception as exc:
            # 예외 경계: 알려진 오류 분류, 예상하지 못한 오류도 안전하게 중단.
            # 원본 PDF/예외 메시지는 로그나 세션 오류에 저장하지 않습니다.
            state['gd_pdf_error'] = classify_pdf_error(exc)
            state['gd_extraction'] = None
    result = state.get('gd_extraction')
    if result is None:
        show_error(st, state.get('gd_pdf_error', 'internal'))
        st.button('같은 PDF 다시 읽기', key='gd_retry_' + doc_key,
                  on_click=retry_pdf, args=(state,))
        return None
    for message in result.blockers:
        st.error(message)
    if result.blockers:
        return None
    for message in result.unresolved:
        st.warning(message)
    return result, doc_key


def render_roster(st, airline, result, doc_key):
    """명부와 이름 수정 화면을 표시하고 편집값을 반환합니다."""
    df = result.df.copy()
    required_review = [i for i, full in enumerate(result.names) if recommendation_for(airline, full)[2] == 'required']

    # Reserve the top table position, then render name inputs below it.
    st.subheader('1. 최종 승무원 명부')
    flight_col, date_col = st.columns(2)
    flight_col.metric('편명', result.flight or '미확인')
    date_col.metric('운항일', result.flight_date.strftime('%Y.%m.%d') if result.flight_date else '미확인')
    a, b, c = st.columns(3)
    a.metric('자동 추출', len(df))
    b.metric('운항 구간', ' → '.join(result.route))
    c.metric('복합 이름 등 확인 참고', len(required_review))
    st.caption('구분* 열의 ▼를 눌러 일반 / 환승을 선택하세요. 이름 수정은 아래 펼침 영역에서 진행하세요. 직책과 여권 만료일은 저장 시 공란 처리됩니다.')
    roster_slot = st.container()

    st.subheader('2. 이름 수정 (선택 사항)')
    st.caption('위 명부의 이름이 맞으면 아래 영역을 열 필요 없이 최종 인원 확인을 진행하세요. '
               '자동 추천은 확정된 여권 정보가 아니므로 원본과 대조하세요.')
    selected = []
    with st.expander(f'이름 수정하기 ({len(result.names)}명) — 필요한 경우만 열기', expanded=False):
        st.caption('모든 승무원의 이름을 수정할 수 있습니다. 수정 내용은 위 명부에 자동 반영됩니다.')
        for i, full in enumerate(result.names):
            suggested, reason, group = recommendation_for(airline, full)
            base = f'gd_name_{doc_key}_{i}'
            st.text(f'{i+1}번 · {full}')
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
            return None
        except (ValueError, KeyError, TypeError) as exc:
            report_unexpected('roster_sync', exc)
            st.error('명부 표 동기화 오류입니다. PDF를 다시 업로드해 주세요.')
            return None
        except Exception as exc:
            report_unexpected('roster_render', exc)
            st.error('명부 화면 처리 중 오류가 발생했습니다. 관리자에게 문의하세요.')
            return None
    state['last'] = raw.copy()
    st.session_state[state_key] = state
    edited = normalize(raw)

    return raw, edited, selected


def review_roster(st, airline, info, result, doc_key, raw, edited, selected, countries, airports):
    """기존 APIS 검증 및 원본 대조 절차를 유지합니다."""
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
        elif tuple(normalize(matches).iloc[0][config.NAME_COLS]) != parts:
            errors.append(f'{i+1}번 이름이 확인 영역과 다릅니다. 이름은 아래 확인 영역에서 수정하세요.')
    if any((r['탑승지*'], r['도착지*']) != result.route for _,r in edited.iterrows()):
        errors.append('명부 운항 구간과 PDF 구간이 다릅니다.')
    for e in errors:
        st.error(e)
    for w in visible_warnings(airline, warnings):
        st.warning(w)
    for note in info['notes']:
        st.caption(note)
    review_key = fingerprint(doc_key, edited.to_json(orient='split', force_ascii=False), expected, selected)
    needs_reconcile = bool(result.unresolved or expected != len(result.df))
    reconciled = not needs_reconcile or st.checkbox('자동 추출 누락/인원 차이를 원본과 대조하고 보정 행을 수정했습니다.', key='gd_reconcile_'+review_key)
    return expected, errors, reconciled, review_key


def render_download(st, result, edited, expected, errors, reconciled, review_key):
    """검증 완료 명부의 XLSX 다운로드를 구성합니다."""
    # 이름 수정 영역과 최종 다운로드 버튼 사이에 지정된 여백을 둡니다.
    st.markdown(f'<div aria-hidden="true" style="height:{config.UI_DOWNLOAD_GAP_PX}px;"></div>', unsafe_allow_html=True)
    # 최종 확인과 현재 명부의 XLSX 다운로드를 버튼 하나로 처리합니다.
    # 검증 오류가 있거나 누락 보정 확인이 끝나지 않으면 다운로드를 비활성화합니다.
    ready = not errors and reconciled
    data = b''
    filename = 'APIS.xlsx'
    if ready:
        try:
            data = export_apis(edited)
            filename = output_filename(result)
        except CodeListError:
            ready = False
            st.error('엑셀 생성 중 APIS 코드 목록을 읽지 못했습니다. data 폴더를 확인하세요.')
        except ImportError:
            ready = False
            st.error('엑셀 생성 라이브러리가 없습니다. requirements.txt를 설치하세요.')
        except ValueError as exc:
            ready = False
            report_unexpected('export_validation', exc)
            st.error('엑셀 저장 조건이 충족되지 않았습니다. 명부와 운항정보를 확인하세요.')
        except Exception as exc:
            ready = False
            report_unexpected('export', exc)
            st.error('엑셀 생성 중 내부 오류가 발생했습니다. 관리자에게 문의하세요.')
    if not ready:
        data = b''
        filename = 'APIS.xlsx'
        st.info('데이터 오류 또는 생성 오류를 해결한 뒤 최종 확인을 진행하세요.')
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
            f'<div style="font-size:{config.UI_DOWNLOAD_NOTE_FONT_PX}px;line-height:1.6;'
            f'margin-top:4px;overflow-wrap:anywhere;">다운로드 파일: {escape(filename)}'
            ' · 버튼을 누르면 확인과 동시에 저장됩니다.</div>',
            unsafe_allow_html=True,
        )


def main():
    """프로그램 실행 순서만 관리합니다. 각 화면/처리는 담당 함수에서 수행합니다."""
    import streamlit as st

    configure_page(st)
    render_header(st)
    prepared = prepare_workspace(st)
    if prepared is None:
        return
    airline, info, countries, airports = prepared

    pdf = render_upload(st, airline, info)
    if pdf is None:
        return
    processed = process_pdf(st, airline, pdf)
    if processed is None:
        return
    result, doc_key = processed

    roster = render_roster(st, airline, result, doc_key)
    if roster is None:
        return
    raw, edited, selected = roster
    expected, errors, reconciled, review_key = review_roster(
        st, airline, info, result, doc_key, raw, edited, selected, countries, airports)
    render_download(st, result, edited, expected, errors, reconciled, review_key)
