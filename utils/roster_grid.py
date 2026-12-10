"""AG Grid 표, 인라인 일반/환승 드롭다운, 편집 상태 동기화."""
import hashlib
import pandas as pd
import config  # UI 크기 및 공통 컬럼 설정의 출처를 명확히 표시
from parsers.common import clean
from utils.name_parser import name_recommendation

def fingerprint(*parts):
    h=hashlib.sha256()
    for part in parts:
        data=part if isinstance(part,bytes) else str(part).encode('utf-8')
        h.update(len(data).to_bytes(8,'big')); h.update(data)
    return h.hexdigest()


# 자동 이름 추천의 검토 유형만 반환하여 복합 이름 참고 건수를 계산합니다.
def name_review_group(full_name):
    return name_recommendation(full_name)[2]


SOURCE_ID = '__gd_source_id'


# PDF 원본 승무원마다 고유 ID를 추가해 이름 수정 시 원래 행을 찾습니다.
def initial_editor_frame(df):
    frame = df.copy().reset_index(drop=True)
    frame[SOURCE_ID] = [f'source-{i}' for i in range(len(frame))]
    return frame



# 임의 행 추가를 막되 추출 실패 인원만큼 보정용 행을 준비합니다.
def fixed_editor_frame(result):
    """Preallocate only detected missing rows; the operator cannot add/delete rows."""
    frame = initial_editor_frame(result.df)
    missing = max(0, result.candidates - len(frame))
    if missing:
        rows = []
        for _ in range(missing):
            row = dict.fromkeys(config.COLS, '')
            row.update({'구분*': 'FM', '여권종류*': 'P',
                        '탑승지*': result.route[0], '도착지*': result.route[1],
                        SOURCE_ID: None})
            rows.append(row)
        frame = pd.concat([frame, pd.DataFrame(rows)], ignore_index=True)
    return frame


# 변경된 이름만 원본 ID로 찾아 반영하고 나머지 수동 편집 데이터는 보존합니다.
def merge_name_changes(frame, previous, current):
    """Apply changed name inputs to their original rows only, retaining other edits."""
    merged = frame.copy().reset_index(drop=True)
    for i, parts in current.items():
        if previous.get(i) == parts:
            continue
        mask = merged[SOURCE_ID].eq(f'source-{i}').fillna(False)
        merged.loc[mask, config.NAME_COLS] = list(parts)
    return merged


# FM/DDT 값만 병합하는 보조 함수입니다. 현재 표는 apply_grid_response를 통해 값을 반영합니다.
def merge_category_changes(frame, categories):
    """Apply explicit per-row choices without overwriting other crew fields."""
    merged = frame.copy().reset_index(drop=True)
    if len(categories) != len(merged) or any(v not in config.CATEGORY_OPTIONS for v in categories):
        raise ValueError('구분 선택값 또는 인원수 오류')
    merged['구분*'] = list(categories)
    return merged


# 표 셀 안에 네이티브 HTML select를 그립니다. 외부 스크립트는 사용하지 않습니다.
CATEGORY_RENDERER_JS = """class CategoryDropdown {
    init(params) {
        this.params = params;
        // 구분 셀 안에 브라우저 기본 드롭다운을 삽입합니다.
        this.select = document.createElement('select');
        this.select.setAttribute('aria-label', '승무원 구분 (일반 / 환승)');
        this.select.title = '일반 / 환승 선택';
        Object.assign(this.select.style, {
            width: '100%', height: `${params.colDef.cellRendererParams.height}px`, border: '1px solid #b8cde2',
            borderRadius: '5px', background: '#eef5fc', color: '#244664',
            fontSize: `${params.colDef.cellRendererParams.fontSize}px`, fontWeight: '600', padding: '0 6px',
            cursor: 'pointer', boxSizing: 'border-box'
        });
        for (const value of params.colDef.cellRendererParams.options) {
            const option = document.createElement('option');
            option.value = value;
            option.textContent = params.colDef.cellRendererParams.labels[value] || value;
            this.select.appendChild(option);
        }
        this.select.value = params.value;
        // 드롭다운 클릭이 AG Grid의 셀 선택/편집 이벤트로 전파되지 않게 합니다.
        for (const event of ['mousedown', 'click', 'dblclick', 'touchstart', 'keydown']) {
            this.select.addEventListener(event, e => e.stopPropagation());
        }
        // 일반/환승을 표시하되 option.value에는 FM/DDT를 사용해 공식 저장 코드를 유지합니다.
        this.select.addEventListener('change', e => {
            e.stopPropagation();
            this.params.node.setDataValue(this.params.column, this.select.value);
        });
    }
    getGui() { return this.select; }
    refresh(params) {
        this.params = params;
        this.select.value = params.value;
        return true;
    }
}"""
GRID_ID = '__gd_grid_row_id'


# AG Grid에 표시할 컬럼과 고유 행 ID를 생성하고 모든 값을 문자열로 정리합니다.
def grid_input(frame):
    # 고유 행 ID로 순서 변경 시에도 PDF 원본 행과의 연결을 유지합니다.
    data = frame.reset_index(drop=True)[config.COLS].copy()
    data = data.apply(lambda col: col.map(clean))
    data[GRID_ID] = [f'row-{i}' for i in range(len(data))]
    return data


# 표에서 반환된 행 ID와 값을 검증하고 편집 허용 컬럼만 원본 명부에 반영합니다.
def apply_grid_response(frame, returned, allow_names=False):
    """Keep original row order and immutable fields; reject malformed grid output."""
    if returned is None:
        return frame.copy()
    data = pd.DataFrame(returned)
    expected = grid_input(frame)
    if data.empty and expected.empty:
        return frame.copy()
    required = set(config.COLS) | {GRID_ID}
    if not required.issubset(data.columns) or len(data) != len(expected):
        raise ValueError('표의 행 또는 열 구성이 변경되었습니다.')
    if data[GRID_ID].duplicated().any() or set(data[GRID_ID]) != set(expected[GRID_ID]):
        raise ValueError('표의 승무원 행 ID가 일치하지 않습니다.')
    data = data.set_index(GRID_ID).loc[expected[GRID_ID]].reset_index(drop=True)
    merged = frame.copy().reset_index(drop=True)
    for col in config.COLS:
        if col == '직책' or (col in config.NAME_COLS and not allow_names):
            continue
        merged[col] = data[col].map(clean)
    if not merged['구분*'].isin(config.CATEGORY_OPTIONS).all():
        raise ValueError('구분은 일반(FM) 또는 환승(DDT)만 가능합니다.')
    return merged


# AG Grid 표의 열, 크기, 셀 편집 및 구분 드롭다운을 구성하고 변경값을 반환합니다.
def render_roster_grid(frame, doc_key, revision, allow_names=False):
    from st_aggrid import AgGrid, JsCode, DataReturnMode
    grid = grid_input(frame)
    column_defs = []
    for col in config.COLS:
        definition = {
            'field': col, 'headerName': col,
            'width': config.UI_COLUMN_WIDTHS.get(col, config.UI_TABLE_OTHER_WIDTH_PX),
            'editable': col != '직책' and (col not in config.NAME_COLS or allow_names),
            'cellDataType': 'text', 'cellEditor': 'agTextCellEditor',
        }
        if col == '직책':
            definition['hide'] = True
        if col == '구분*':
            definition.update({
                'width': config.UI_CATEGORY_WIDTH_PX, 'minWidth': 94, 'pinned': 'left',
                'lockPinned': True, 'editable': False,
                'cellRenderer': JsCode(CATEGORY_RENDERER_JS),
                'cellRendererParams': {'options': list(config.CATEGORY_OPTIONS), 'labels': config.CATEGORY_LABELS,
                    'height': config.UI_CATEGORY_HEIGHT_PX, 'fontSize': config.UI_CATEGORY_FONT_PX,
                    'suppressMouseEventHandling': JsCode('function(p) { return true; }')},
                'cellStyle': {'display': 'flex', 'alignItems': 'center', 'padding': '0 8px'},
            })
        column_defs.append(definition)
    column_defs.append({'field': GRID_ID, 'hide': True, 'editable': False})
    # 행 추가/삭제 기능 없이 기존 행의 허용된 셀만 수정하도록 구성합니다.
    grid_options = {
        'columnDefs': column_defs,
        'defaultColDef': {'sortable': False, 'filter': False, 'resizable': True,
                          'suppressMovable': True},
        'rowHeight': config.UI_TABLE_ROW_PX, 'headerHeight': config.UI_TABLE_HEADER_PX,
        'stopEditingWhenCellsLoseFocus': True,
        'suppressContextMenu': True,
        'getRowId': JsCode('function(p) { return p.data.__gd_grid_row_id; }'),
    }
    # 표 높이는 인원에 맞춰 늘리되 너무 길어지면 내부 스크롤을 사용합니다.
    table_height = min(config.UI_TABLE_MAX_PX,
        len(grid) * config.UI_TABLE_ROW_PX + config.UI_TABLE_HEADER_PX + 24)
    # AG Grid는 별도 컴포넌트(iframe)이므로 Streamlit의 CSS 대신
    # custom_css로 표 내부의 글자와 간격을 변경합니다.
    grid_css = {
        '.ag-cell': {'font-size': f'{config.UI_TABLE_FONT_PX}px',
                     'line-height': f'{config.UI_TABLE_ROW_PX - 2}px'},
        '.ag-header-cell-text': {'font-size': f'{config.UI_TABLE_HEADER_FONT_PX}px',
                                 'font-weight': '600'},
        '.ag-header-cell': {'font-size': f'{config.UI_TABLE_HEADER_FONT_PX}px'},
        '.ag-cell input': {'font-size': f'{config.UI_TABLE_FONT_PX}px'},
    }
    # 셀 변경 이벤트가 발생하면 Python으로 수정된 표를 돌려보냅니다.
    response = AgGrid(grid, gridOptions=grid_options, height=table_height,
        key=f'gd_edit_grid_{doc_key}_{revision}', theme='streamlit',
        update_on=['cellValueChanged'], data_return_mode=DataReturnMode.AS_INPUT,
        allow_unsafe_jscode=True, enable_enterprise_modules=False,
        custom_css=grid_css)
    return apply_grid_response(frame, response['data'], allow_names)
