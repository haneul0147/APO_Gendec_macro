"""가상 데이터 기반 회귀 테스트. 실행: python APIS_GD.py --self-test."""
import io
import zipfile
from datetime import date
import pandas as pd
import pdfplumber
from lxml import etree as ET
from config import COLS, NAME_COLS, CATEGORY_OPTIONS, CATEGORY_LABELS
from parsers.atlas import ROW, extract_pdf
from parsers.common import Extraction, extract_flight_date, output_filename, parse_crew_date
from parsers.cargolux import extract_cargolux, parse_birth_date
from utils.name_parser import name_options, name_recommendation, name_words, cargolux_name_recommendation
from utils.roster_grid import (SOURCE_ID, CATEGORY_RENDERER_JS, name_review_group, initial_editor_frame, fixed_editor_frame, merge_name_changes, merge_category_changes, grid_input, apply_grid_response, fingerprint)
from utils.validator import normalize, validate
from utils.data_loader import CodeListError, read_template_codes
from utils.excel_export import export_apis, sheet_path, tag, APIS_NOTICE

def self_test():
    """Run synthetic regression tests locally: python APIS_GD.py --self-test."""
    import unittest

    # 자동화 회귀 테스트 모음.
    class APISChecks(unittest.TestCase):
        # 테스트용 가상 승무원 명부를 준비합니다.
        def setUp(self):
            self.df = pd.DataFrame([
                ['FM', 'SANCHEZ ROJAS', 'VICTOR', '', 'ESP', '1986.03.18',
                 'M', 'CA', 'P', 'TEST1234', 'ESP', '2031.01.14', 'ICN', 'HAN']
            ], columns=COLS)

        # 테스트에서 고정된 날짜와 코드 목록으로 검증을 실행합니다.
        def check(self, df):
            return validate(normalize(df), {'ESP', 'USA'}, {'ICN', 'HAN'},
                            today=date(2026, 12, 8))

        # 테스트: 복합 성씨 분리 후보 확인.
        def test_sanchez_rojas(self):
            self.assertEqual(name_options('Sanchez Rojas Victor'), [
                ('SANCHEZ', 'ROJAS', 'VICTOR'),
                ('SANCHEZ', 'ROJAS VICTOR', ''),
                ('SANCHEZ ROJAS', 'VICTOR', '')])

        # 테스트: 쉼표/별표/복합 성씨 자동 추천 확인.
        def test_name_recommendations(self):
            cases = [
                ('SANCHEZ ROJAS VICTOR', ('SANCHEZ ROJAS','VICTOR','')),
                ('SANCHEZ ROJAS, VICTOR', ('SANCHEZ ROJAS','VICTOR','')),
                ('SANCHEZ ROJAS VICTOR *', ('SANCHEZ ROJAS','VICTOR','')),
                ('SANCHEZ ROJAS, VICTOR*', ('SANCHEZ ROJAS','VICTOR','')),
                ('PFLUCKER SICHERI ERIK AUGUSTO', ('PFLUCKER SICHERI','ERIK','AUGUSTO')),
                ('SMITH ROBERT WAYNE', ('SMITH','ROBERT','WAYNE')),
                ('GARCIA LOPEZ, JUAN CARLOS', ('GARCIA LOPEZ','JUAN','CARLOS')),
                ('VAN DER BERG JOHN', ('VAN DER BERG','JOHN','')),
                ("O'CONNOR JOHN", ("O'CONNOR",'JOHN','')),
                ('UNKNOWN SURNAME UNKNOWN GIVEN', ('UNKNOWN','SURNAME','UNKNOWN GIVEN')),
            ]
            for full, expected in cases:
                with self.subTest(full=full):
                    self.assertEqual(name_recommendation(full)[0], expected)
            self.assertEqual(len(name_words('SANCHEZ ROJAS VICTOR *')), 3)
            self.assertEqual(name_review_group('UNKNOWN SURNAME UNKNOWN GIVEN'), 'required')

        # 테스트: 쉼표가 포함된 PDF 행 추출 확인.
        def test_comma_row_parsing(self):
            line = '1 SANCHEZ ROJAS, VICTOR * FO TEST1234 03/18/1986 M USA 01/14/2031'
            m = ROW.match(line)
            self.assertIsNotNone(m)
            self.assertEqual(name_recommendation(m.group('name'))[0], ('SANCHEZ ROJAS','VICTOR',''))

        # 테스트: PDF가 날짜 내부에 공백을 삽입하는 경우 (가상 데이터).
        def test_spaced_crew_dates(self):
            for raw in ('09/19/1980', '9/19/1980', '0 9 /19/1980',
                        '09 / 1 9 / 1 9 8 0', '09/19/19\u00a080',
                        '0\t9/19/1980'):
                with self.subTest(raw=raw):
                    self.assertEqual(parse_crew_date(raw), '1980.09.19')
            line = 'DFW 1 SAMPLE COLIN CA TEST1234 0 9 /19/1980 M USA 0 4/30/20 34 DeparturePlace:'
            match = ROW.match(line)
            self.assertIsNotNone(match)
            self.assertEqual(match.group('passport'), 'TEST1234')
            self.assertEqual(match.group('name'), 'SAMPLE COLIN')
            self.assertEqual(parse_crew_date(match.group('expiry')), '2034.04.30')

        # 테스트: 잘못된 날짜는 추정하지 않고 차단합니다.
        def test_invalid_spaced_dates(self):
            for raw in ('0 2/30/1980', '13/01/1980', '09/19/198', '09/19/19800', '09/19/19X0'):
                with self.subTest(raw=raw):
                    with self.assertRaises(ValueError):
                        parse_crew_date(raw)

        # 테스트: 4명 중 첫 행에 불규칙 날짜가 있어도 원래 순서대로 모두 추출합니다.
        # 실제 고객 개인정보 대신 가상의 이름/여권번호를 사용합니다.
        def test_extract_spaced_dates_four_crew(self):
            from unittest.mock import MagicMock, patch
            text = '\n'.join([
                'Flight 5Y1234 Date Dec/9/26', 'Departure from DFW Arrival at ICN',
                'AIR ID NAME PAXPS PASSPORT BIRTH GEN NTLY PASSP',
                'DFW 1 SAMPLE COLIN CA TEST1001 0 9 /19/1980 M USA 04/30/2034 DeparturePlace:',
                'ICN 2 SAMPLE ALEX FO TEST1002 03/19/1981 M USA 0 5 /12/2035',
                '3 SAMPLE JAMES LEE FO TEST1003 11/25/1976 M USA 06/26/2035',
                '4 SAMPLE JASON HOWARD FO TEST1004 11/03/1971 M USA 05/12/2035',
                'DECLARATION OF HEALTH',
            ])
            page = MagicMock()
            pdf = MagicMock()
            pdf.pages = [page]
            for birth, expected in [('0 9 /19/1980', 4), ('0 2 /30/1980', 3)]:
                page.extract_text.return_value = text.replace('0 9 /19/1980', birth)
                with patch.object(pdfplumber, 'open') as mocked:
                    mocked.return_value.__enter__.return_value = pdf
                    r = extract_pdf(b'synthetic')
                self.assertEqual(r.candidates, 4)
                self.assertEqual(len(r.df), expected)
                self.assertEqual(len(r.unresolved), 4 - expected)
                self.assertFalse(r.blockers)
                self.assertEqual(output_filename(r), '20261209_5Y1234_DFW-ICN.xlsx')
                if expected == 4:
                    self.assertEqual(r.df['여권번호*'].tolist(), ['TEST1001','TEST1002','TEST1003','TEST1004'])
                    self.assertEqual(r.df.iloc[0]['생년월일*'], '1980.09.19')
                    self.assertEqual(r.df.iloc[1]['만료일자'], '2035.05.12')
                    self.assertEqual(len(fixed_editor_frame(r)), 4)

        # 테스트: 다양한 복합 성씨 후보 확인.
        def test_other_compound_surnames(self):
            cases = [
                ('Van Der Berg John', ('VAN DER BERG', 'JOHN', '')),
                ('De La Cruz Miguel', ('DE LA CRUZ', 'MIGUEL', '')),
                ('Garcia Lopez Juan Carlos', ('GARCIA LOPEZ', 'JUAN', 'CARLOS')),
                ('Garcia Lopez Juan Carlos', ('GARCIA LOPEZ', 'JUAN CARLOS', '')),
                ('Anne-Marie Smith', ('ANNE-MARIE', 'SMITH', '')),
                ("O'Connor John", ("O'CONNOR", 'JOHN', '')),
            ]
            for full, expected in cases:
                with self.subTest(full=full, expected=expected):
                    self.assertIn(expected, name_options(full))

        # 테스트: 일반 3단어 이름 분리 확인.
        def test_standard_three_part_name(self):
            self.assertEqual(name_options('Gardner George Jesse')[0],
                             ('GARDNER', 'GEORGE', 'JESSE'))

        # 테스트: 2단어 및 단일 이름 처리 확인.
        def test_simple_and_single_word_names(self):
            self.assertEqual(name_options('Smith John'), [('SMITH', 'JOHN', '')])
            self.assertEqual(name_options('Cher'), [('CHER', '', '')])
            self.assertEqual(name_options(''), [('', '', '')])

        # 테스트: 공백 정리 및 이름 단어 보존 확인.
        def test_whitespace_and_token_preservation(self):
            for full in ('  Sanchez   Rojas Victor ', 'De La Cruz Miguel',
                         'Garcia Lopez Juan Carlos', "O'Connor John"):
                for option in name_options(full):
                    self.assertEqual(' '.join(filter(None, option)),
                                     ' '.join(full.upper().split()))
                self.assertEqual(len(set(name_options(full))), len(name_options(full)))

        # 테스트: 이름 검토 유형 분류 확인.
        def test_review_groups(self):
            self.assertEqual(name_review_group('Van Der Berg John'), 'required')
            self.assertEqual(name_review_group('Garcia Lopez Juan Carlos'), 'required')
            self.assertEqual(name_review_group('Sanchez Rojas Victor'), 'required')
            self.assertEqual(name_review_group('Gardner George Jesse'), 'optional')
            self.assertEqual(name_review_group('Smith John'), 'simple')
            self.assertEqual(name_review_group('Cher'), 'required')

        # 테스트: 정상 명부 검증 확인.
        def test_valid(self):
            self.assertEqual(self.check(self.df), ([], []))

        # 테스트: 잘못된 필드 차단 확인.
        def test_invalid(self):
            self.df.loc[0, ['여권번호*', '국적*', '생년월일*', '직책', '도착지*']] = [
                'X$', 'ZZZ', '2099.01.01', 'FOOO', 'XXX']
            errors, _ = self.check(self.df)
            for expected in ('여권번호', '국적*', '생년월일이 미래', '직책', '도착지*',
                             '여권 만료일이 생년월일보다 이전'):
                self.assertTrue(any(expected in e for e in errors), expected)

        # 테스트: FM/DDT 허용값 확인.
        def test_category_options(self):
            for category in CATEGORY_OPTIONS:
                self.df.loc[0, '구분*'] = category
                self.assertEqual(self.check(self.df), ([], []))
            self.df.loc[0, '구분*'] = 'OTHER'
            self.assertTrue(any('구분은 FM 또는 DDT' in e for e in self.check(self.df)[0]))

        # 테스트: 구분 변경 후 다른 편집값 유지 확인.
        def test_category_changes_preserve_other_edits(self):
            frame = initial_editor_frame(pd.concat([self.df, self.df], ignore_index=True))
            frame.loc[1, '여권번호*'] = 'MANUAL123'
            changed = merge_category_changes(frame, ['FM', 'DDT'])
            self.assertEqual(changed['구분*'].tolist(), ['FM', 'DDT'])
            self.assertTrue(frame.drop(columns='구분*').equals(changed.drop(columns='구분*')))
            renamed = merge_name_changes(changed, {}, {1: ('NEW LAST', 'FIRST', '')})
            self.assertEqual(renamed.loc[1, '구분*'], 'DDT')
            self.assertEqual(renamed.loc[1, '여권번호*'], 'MANUAL123')
            self.assertEqual(merge_category_changes(renamed, ['DDT', 'FM'])['구분*'].tolist(), ['DDT', 'FM'])
            with self.assertRaises(ValueError):
                merge_category_changes(frame, ['OTHER', 'FM'])
            with self.assertRaises(ValueError):
                merge_category_changes(frame, ['FM'])

        # 테스트: 누락 보정 행 생성 확인.
        def test_fixed_editor_recovery(self):
            result = Extraction(self.df, candidates=3, route=('ICN','HAN'))
            frame = fixed_editor_frame(result)
            self.assertEqual(len(frame), 3)
            self.assertEqual(frame['구분*'].tolist(), ['FM'] * 3)
            self.assertEqual(frame.loc[1, '여권종류*'], 'P')
            self.assertEqual(frame.loc[1, '탑승지*'], 'ICN')
            self.assertTrue(pd.isna(frame.loc[1, SOURCE_ID]))
            result.candidates = 1
            self.assertEqual(len(fixed_editor_frame(result)), 1)

        # 테스트: 중복 여권번호 검사 확인.
        def test_duplicate(self):
            errors, _ = self.check(pd.concat([self.df, self.df], ignore_index=True))
            self.assertIn('중복 여권번호 확인', errors)

        # 테스트: 여권 만료 경고 확인.
        def test_expiry_warning(self):
            self.df.loc[0, '만료일자'] = '2025.01.14'
            errors, warnings = self.check(self.df)
            self.assertFalse(errors)
            self.assertTrue(warnings)

        # 테스트: 이름 변경 후 다른 열 유지 확인.
        def test_name_edit_preserves_other_columns(self):
            initial = initial_editor_frame(self.df)
            initial.loc[0, '직책'] = 'FO'
            initial.loc[0, '여권번호*'] = 'NEW1234'
            initial.loc[0, 'Middle이름'] = 'EDITED'
            changed = merge_name_changes(initial, {0: ('SANCHEZ','ROJAS','VICTOR')},
                                         {0: ('SANCHEZ ROJAS','VICTOR','')})
            self.assertEqual(tuple(changed.loc[0, NAME_COLS]), ('SANCHEZ ROJAS','VICTOR',''))
            self.assertEqual(changed.loc[0, '직책'], 'FO')
            self.assertEqual(changed.loc[0, '여권번호*'], 'NEW1234')

        # 테스트: 다른 행 및 수동 보정 행 유지 확인.
        def test_name_edit_preserves_added_and_other_rows(self):
            frame = initial_editor_frame(pd.concat([self.df, self.df], ignore_index=True))
            frame.loc[1, 'Last이름*'] = 'MANUAL'
            added = frame.iloc[[0]].copy()
            added[SOURCE_ID] = None
            added['Last이름*'] = 'ADDED'
            frame = pd.concat([frame, added], ignore_index=True)
            before = {0: ('SANCHEZ','ROJAS','VICTOR'), 1: ('SANCHEZ','ROJAS','VICTOR')}
            after = {**before, 0: ('SANCHEZ ROJAS','VICTOR','')}
            changed = merge_name_changes(frame, before, after)
            self.assertEqual(changed['Last이름*'].tolist(), ['SANCHEZ ROJAS','MANUAL','ADDED'])
            self.assertNotIn(SOURCE_ID, normalize(changed).columns)

        # 테스트: 운항일/파일명 생성 확인.
        def test_flight_date_and_filename(self):
            self.assertEqual(extract_flight_date('Flight 5Y859 Date Dec/8/26'), date(2026,12,8))
            r = Extraction(self.df, flight='5Y859', route=('ICN','HAN'), flight_date=date(2026,12,8))
            self.assertEqual(output_filename(r), '20261208_5Y859_ICN-HAN.xlsx')

        # 테스트: 공식 양식과 동일한 9행 시작, 시트, 병합 및 FM/DDT 저장 확인.
        def test_export_starts_at_row_nine(self):
            second = self.df.copy()
            second.loc[0, '구분*'] = 'DDT'
            second.loc[0, '여권번호*'] = 'TEST0002'
            frame = pd.concat([self.df, second], ignore_index=True)
            output = export_apis(frame)
            with zipfile.ZipFile(io.BytesIO(output)) as z:
                self.assertIsNone(z.testzip())
                roster = ET.fromstring(z.read(sheet_path(z, '승무원명부_입력용')))
                cells = {c.get('r'): c for c in roster.iter(tag('c'))}
                def val(ref):
                    c = cells.get(ref)
                    return ''.join(t.text or '' for t in c.iter(tag('t'))) if c is not None else ''
                self.assertEqual(val('A1'), APIS_NOTICE)
                self.assertEqual(val('A4'), '승무원정보')
                self.assertEqual(val('A5'), '구분*')
                for row in range(6, 9):
                    self.assertTrue(all(not val(f'{col}{row}') for col in 'ABCDEFGHIJKLMN'))
                self.assertEqual(val('A9'), 'FM')
                self.assertEqual(val('A10'), 'DDT')
                self.assertEqual(val('B9'), 'SANCHEZ ROJAS')
                self.assertEqual(val('F9'), '860318')
                self.assertEqual(val('H9'), '')
                self.assertEqual(val('L9'), '')
                self.assertEqual(roster.find(tag('dimension')).get('ref'), 'A1:N10')
                self.assertNotIn('xl/vbaProject.bin', z.namelist())
                self.assertEqual({m.get('ref') for m in roster.iter(tag('mergeCell'))}, {'A1:N3','A4:H4','I4:L4','M4:N4'})
                for dv in roster.iter(tag('dataValidation')):
                    self.assertRegex(dv.get('sqref'), r'^[A-Z]+9:')
                book = ET.fromstring(z.read('xl/workbook.xml'))
                sheets = list(book.find(tag('sheets')))
                self.assertEqual([x.get('name') for x in sheets], ['승무원명부_입력용','작성방법','코드'])
                self.assertEqual(sheets[2].get('state'), 'hidden')
                guide = ET.fromstring(z.read(sheet_path(z, '작성방법')))
                self.assertIn('ㅇ일반 : FM, 통과/환승 : DDT', ''.join(t.text or '' for t in guide.iter(tag('t'))))

        # 테스트: 화면 한글 레이블과 내부 저장 코드를 분리합니다.
        def test_category_display_labels(self):
            self.assertEqual(CATEGORY_LABELS, {'FM': '일반', 'DDT': '환승'})
            self.assertEqual(tuple(CATEGORY_LABELS), CATEGORY_OPTIONS)
            self.assertIn('option.value = value;', CATEGORY_RENDERER_JS)
            self.assertIn('cellRendererParams.labels[value]', CATEGORY_RENDERER_JS)
            frame = initial_editor_frame(self.df)
            returned = grid_input(frame)
            returned.loc[0, '구분*'] = 'DDT'
            self.assertEqual(apply_grid_response(frame, returned).loc[0, '구분*'], 'DDT')

        def test_external_code_lists(self):
            countries, airports = read_template_codes()
            self.assertEqual(len(countries), 280)
            self.assertEqual(len(airports), 9733)
            self.assertTrue({'USA','AUS','KOR','ESP'} <= countries)
            self.assertTrue({'ICN','HAN','SIN','PVG'} <= airports)

        # 테스트: 실행 폴더가 바뀌어도 프로젝트 내 코드 목록을 읽습니다.
        def test_reference_codes_other_working_directory(self):
            import os
            from tempfile import TemporaryDirectory
            original = os.getcwd()
            with TemporaryDirectory() as folder:
                try:
                    os.chdir(folder)
                    self.assertEqual(tuple(map(len, read_template_codes())), (280, 9733))
                finally:
                    os.chdir(original)

        # 테스트: Windows 메모장 인코딩을 지원합니다.
        def test_reference_codes_bom(self):
            from tempfile import TemporaryDirectory
            from pathlib import Path
            with TemporaryDirectory() as folder:
                p = Path(folder)
                (p / 'country_codes.txt').write_text('USA\nITA\n', encoding='utf-8-sig')
                (p / 'airport_codes.txt').write_text('ICN\nMXP\n', encoding='utf-16')
                self.assertEqual(read_template_codes(p), (frozenset({'USA', 'ITA'}), frozenset({'ICN', 'MXP'})))

        # 테스트: 누락 또는 확장자 중복 시 구체적인 오류가 표시됩니다.
        def test_reference_codes_missing(self):
            from tempfile import TemporaryDirectory
            from pathlib import Path
            with TemporaryDirectory() as folder:
                p = Path(folder)
                with self.assertRaisesRegex(CodeListError, 'data 폴더'):
                    read_template_codes(p / 'missing')
                with self.assertRaisesRegex(CodeListError, 'country_codes.txt'):
                    read_template_codes(p)
                (p / 'country_codes.txt.txt').write_text('USA', encoding='utf-8')
                with self.assertRaisesRegex(CodeListError, '중복 확장자'):
                    read_template_codes(p)
                (p / 'country_codes.txt').write_text('USA', encoding='utf-8')
                with self.assertRaisesRegex(CodeListError, 'airport_codes.txt'):
                    read_template_codes(p)

        # 테스트: 손상된 목록을 임의로 보정하거나 검증을 우회하지 않습니다.
        def test_reference_codes_invalid(self):
            from tempfile import TemporaryDirectory
            from pathlib import Path
            for raw, message in [(b'', '비어'), (b'USA ABCD', '형식'), (b'USA USA', '중복'), (b'\x80', '인코딩')]:
                with self.subTest(message=message), TemporaryDirectory() as folder:
                    p = Path(folder)
                    (p / 'country_codes.txt').write_bytes(raw)
                    with self.assertRaisesRegex(CodeListError, message):
                        read_template_codes(p)

        # 테스트: 표 변경값 반영 및 이름 보호 확인.
        def test_inline_grid_category_and_other_edits(self):
            frame = initial_editor_frame(self.df)
            returned = grid_input(frame)
            returned.loc[0, '구분*'] = 'DDT'
            returned.loc[0, '여권번호*'] = 'NEW123'
            returned.loc[0, 'Last이름*'] = 'UNAUTHORIZED'
            output = apply_grid_response(frame, returned)
            self.assertEqual(output.loc[0, '구분*'], 'DDT')
            self.assertEqual(output.loc[0, '여권번호*'], 'NEW123')
            self.assertEqual(output.loc[0, 'Last이름*'], 'SANCHEZ ROJAS')
            self.assertEqual(output.loc[0, SOURCE_ID], 'source-0')
            changed = merge_name_changes(output, {}, {0: ('SANCHEZ', 'ROJAS', 'VICTOR')})
            self.assertEqual(changed.loc[0, '구분*'], 'DDT')
            self.assertEqual(changed.loc[0, '여권번호*'], 'NEW123')

        # 테스트: 표 행 ID와 잘못된 구분값 검사 확인.
        def test_inline_grid_row_ids_and_invalid_value(self):
            frame = initial_editor_frame(pd.concat([self.df, self.df], ignore_index=True))
            returned = grid_input(frame)
            returned.loc[1, '구분*'] = 'DDT'
            result = apply_grid_response(frame, returned.iloc[::-1])
            self.assertEqual(result['구분*'].tolist(), ['FM', 'DDT'])
            with self.assertRaises(ValueError):
                apply_grid_response(frame, returned.iloc[:1])
            returned.loc[0, '구분*'] = 'INVALID'
            with self.assertRaises(ValueError):
                apply_grid_response(frame, returned)

        # 테스트: 문서/편집 상태 식별값 변경 확인.
        def test_fingerprint_changes(self):
            self.assertNotEqual(fingerprint('doc', 'before'), fingerprint('doc', 'after'))

        # CARGOLUX 신규 테스트: 실제 PDF 정보 대신 가상 이름/여권번호만 사용합니다.
        def test_cargolux_case_names(self):
            cases = [
                ('EXAMPLE Dario PIC', ('EXAMPLE', 'DARIO', '')),
                ('EXAMPLE SECOND Rodolfo', ('EXAMPLE SECOND', 'RODOLFO', '')),
                ('EXAMPLE ALBERTO', ('EXAMPLE', 'ALBERTO', '')),
                ('EXAMPLE SECOND, Alex James PIC', ('EXAMPLE SECOND', 'ALEX', 'JAMES')),
                ('SAMPLE Alex James', ('SAMPLE', 'ALEX', 'JAMES')),
                ('SMITH ROBERT WAYNE', ('SMITH', 'ROBERT', 'WAYNE')),
            ]
            for full, expected in cases:
                self.assertEqual(cargolux_name_recommendation(full)[0], expected)

        def test_cargolux_birth_date(self):
            flight_date = date(2026, 12, 9)
            for raw, expected in [('12/04/73', '1973.04.12'), ('1 4 /11/8 6', '1986.11.14'),
                                  ('02/01/01', '2001.01.02'), ('31/12/1968', '1968.12.31')]:
                self.assertEqual(parse_birth_date(raw, flight_date), expected)
            for raw in ('31/02/73', '12/13/73', '31/12/26', '1/2/7'):
                with self.assertRaises(ValueError):
                    parse_birth_date(raw, flight_date)

        def test_cargolux_cv_and_c8(self):
            from unittest.mock import MagicMock, patch
            from parsers import extract_for
            page = MagicMock()
            pdf = MagicMock()
            pdf.pages = [page]
            for code in ('CV1234', 'C81234'):
                page.extract_text.return_value = '\n'.join([
                    'Operator CARGOLUX Aircraft 748', f'Flight {code} Date 09/Dec/26',
                    'Departure from MXP Arrival at ICN',
                    'Port ID Name Pax Pos Passport Birth Date G Ntly',
                    'MXP 1 EXAMPLE Dario PIC BC TEST1001 12/04/73 M ITA Departure Place:',
                    'ICN 2 EXAMPLE SECOND Rodolfo FO TEST1002 02/01/91 M PRT',
                    '3 SAMPLE ALBERTO FO TEST1003 14/11/86 M ITA',
                    'DECLARATION OF HEALTH'])
                with patch.object(pdfplumber, 'open') as mocked:
                    mocked.return_value.__enter__.return_value = pdf
                    r = extract_for('cargolux', b'synthetic')
                    wrong = extract_for('atlas', b'synthetic')
                self.assertFalse(r.blockers or r.unresolved)
                self.assertEqual(r.candidates, 3)
                self.assertEqual(r.df['Last이름*'].tolist(), ['EXAMPLE', 'EXAMPLE SECOND', 'SAMPLE'])
                self.assertEqual(r.df['First이름'].tolist(), ['DARIO','RODOLFO','ALBERTO'])
                self.assertEqual(r.df['만료일자'].tolist(), ['', '', ''])
                self.assertEqual(output_filename(r), f'20261209_{code}_MXP-ICN.xlsx')
                self.assertTrue(wrong.blockers)
                self.assertEqual(validate(r.df, *read_template_codes())[0], [])
                # 9행부터 저장, 앞의 6~8행은 빈 채로 유지합니다.
                from openpyxl import load_workbook
                r.df.loc[1, '구분*'] = 'DDT'
                ws = load_workbook(io.BytesIO(export_apis(r.df)))['승무원명부_입력용']
                self.assertEqual(ws['A9'].value, 'FM')
                self.assertEqual(ws['A10'].value, 'DDT')
                self.assertEqual(ws['F9'].value, '730412')
                self.assertIsNone(ws['L9'].value)

        def test_cargolux_unparsed_row_and_wrong_header(self):
            from unittest.mock import MagicMock, patch
            page = MagicMock()
            pdf = MagicMock(); pdf.pages = [page]
            text = ('Operator CARGOLUX\nFlight CV1234 Date 09/Dec/26\n'
                    'Departure from MXP Arrival at ICN\n'
                    'Port ID Name Pax Pos Passport Birth Date G Ntly\n'
                    'MXP 1 EXAMPLE Alex FO TEST1001 31/02/73 M ITA\n'
                    '2 SAMPLE BOB FO TEST1002 12/04/73 M ITA\nDECLARATION OF HEALTH')
            for t, expected in [(text, 2), (text.replace('Port ID Name Pax Pos Passport Birth Date G Ntly', 'UNKNOWN HEADER'), 0)]:
                page.extract_text.return_value = t
                with patch.object(pdfplumber, 'open') as mocked:
                    mocked.return_value.__enter__.return_value = pdf
                    r = extract_cargolux(b'synthetic')
                self.assertEqual(r.candidates, expected)
                if expected:
                    self.assertEqual(len(r.unresolved), 1)
                    self.assertEqual(len(fixed_editor_frame(r)), 2)
                else:
                    self.assertTrue(r.blockers)

        def test_silkway_dates(self):
            from parsers.silkway import parse_birth_date, parse_flight_date
            flight = date(2026, 12, 10)
            self.assertEqual(parse_flight_date('Flight No : 7L 0128 Date :10 DEC 2026 (UTC)'), flight)
            self.assertEqual(parse_birth_date('18FEB87', flight), '1987.02.18')
            self.assertEqual(parse_birth_date('14JUL79', flight), '1979.07.14')
            self.assertEqual(parse_birth_date('29FEB00', flight), '2000.02.29')
            for raw in ('31FEB87','18XYZ87','01JAN2027'):
                with self.assertRaises(ValueError):
                    parse_birth_date(raw, flight)

        def test_silkway_passport_selection(self):
            from parsers.silkway import passport_tokens, select_passport
            self.assertEqual(select_passport(passport_tokens('C12345678 / S12345678')), 'S12345678')
            self.assertEqual(select_passport(['123456789']), '123456789')
            self.assertEqual(select_passport(['C11111111']), 'C11111111')
            self.assertEqual(select_passport(['C111','A222','S333']), 'S333')
            for values in ([], ['C111','A222'], ['S111','S222']):
                with self.assertRaises(ValueError):
                    select_passport(values)

        def test_silkway_country_mapping(self):
            from utils.data_loader import read_alpha2_codes
            from parsers.silkway import convert_country
            mapping = read_alpha2_codes()
            self.assertEqual(len(mapping), 249)
            self.assertEqual(convert_country('AZ', mapping), 'AZE')
            self.assertEqual(convert_country('RU', mapping), 'RUS')
            self.assertEqual(convert_country('RUS', mapping), 'RUS')
            with self.assertRaises(ValueError):
                convert_country('QQ', mapping)

        def test_silkway_group_passport_rows(self):
            from parsers.silkway import group_crew_lines
            groups, errors = group_crew_lines([
                (10, ('CPT','EXAMPLE','ALPHA','18FEB87','M','AZ','C111')),
                (20, ('','','','','','','S111')),
                (30, ('F/M','SAMPLE','BETA','14JUL79','M','RU','123456789')),
            ])
            self.assertFalse(errors)
            self.assertEqual(len(groups), 2)
            self.assertEqual(groups[0]['passports'], ['C111','S111'])
            self.assertEqual(groups[1]['passports'], ['123456789'])
            _, errors = group_crew_lines([(10, ('','','','','','','S111'))])
            self.assertTrue(errors)

        def test_silkway_parser_and_export(self):
            from unittest.mock import MagicMock, patch
            from parsers import extract_for
            from openpyxl import load_workbook
            page = MagicMock()
            page.extract_text.return_value = ('Operator : SILK WAY WEST AIRLINES\n'
                'Flight No : 7L 0128 Date :10 DEC 2026 (UTC)\nDeparture from : ALA Arrival at: ICN')
            pdf = MagicMock(); pdf.pages = [page]
            lines = [(10, ('CPT','EXAMPLE','ALPHA','18FEB87','M','AZ','C111')),
                     (20, ('','','','','','','S111')),
                     (30, ('FOC','SAMPLE','BETA','27FEB76','M','AZ','C222 / S222')),
                     (40, ('F/M','TEST','GAMMA','14JUL79','M','RU','123456789'))]
            with patch.object(pdfplumber, 'open') as mocked, patch('parsers.silkway.crew_lines', return_value=lines):
                mocked.return_value.__enter__.return_value = pdf
                r = extract_for('silkway', b'synthetic')
                wrong = extract_for('atlas', b'synthetic')
            self.assertFalse(r.blockers or r.unresolved)
            self.assertTrue(wrong.blockers)
            self.assertEqual(r.candidates, 3)
            self.assertEqual(r.df['여권번호*'].tolist(), ['S111','S222','123456789'])
            self.assertEqual(r.df['국적*'].tolist(), ['AZE','AZE','RUS'])
            self.assertEqual(r.df['직책'].tolist(), ['','',''])
            self.assertEqual(output_filename(r), '20261210_7L0128_ALA-ICN.xlsx')
            self.assertFalse(validate(r.df,*read_template_codes())[0])
            r.df.loc[1,'구분*'] = 'DDT'
            ws = load_workbook(io.BytesIO(export_apis(r.df)))['승무원명부_입력용']
            self.assertEqual((ws['A9'].value, ws['A10'].value), ('FM','DDT'))
            self.assertEqual((ws['F9'].value, ws['J9'].value, ws['K9'].value), ('870218','S111','AZE'))
            self.assertIsNone(ws['H9'].value)
            self.assertIsNone(ws['L9'].value)

        def test_silkway_ambiguous_passports_require_correction(self):
            from unittest.mock import MagicMock, patch
            from parsers import extract_for
            page = MagicMock()
            page.extract_text.return_value = ('Operator : SILK WAY WEST AIRLINES\n'
                'Flight No : 7L 0128 Date :10 DEC 2026 (UTC)\nDeparture from : ALA Arrival at: ICN')
            pdf = MagicMock(); pdf.pages = [page]
            lines = [(10, ('CPT','EXAMPLE','ALPHA','18FEB87','M','AZ','C111 / C222'))]
            with patch.object(pdfplumber, 'open') as mocked, patch('parsers.silkway.crew_lines', return_value=lines):
                mocked.return_value.__enter__.return_value = pdf
                r = extract_for('silkway', b'synthetic')
            self.assertEqual(r.candidates, 1)
            self.assertTrue(r.unresolved)
            self.assertEqual(r.df.iloc[0]['여권번호*'], '')
            self.assertTrue(validate(r.df,*read_template_codes())[0])

        # 설정에 항공사를 추가해도 공통 코드 변경 없이 연결되는지 검사합니다.
        def test_registry_new_airline_dispatch(self):
            from unittest.mock import patch
            import config
            from parsers import extract_for
            from utils.name_parser import recommendation_for
            from utils.airline_registry import airline_info
            sample = {'label':'TEST AIR', 'codes':'ZZ', 'logo':'test.png',
                      'parser':'parsers.atlas:extract_pdf'}
            with patch.dict(config.AIRLINES, {'testair': sample}), \
                 patch('parsers.atlas.extract_pdf', return_value='test-result') as parser:
                self.assertEqual(extract_for('testair', b'example', 'DDT'), 'test-result')
                parser.assert_called_once_with(b'example', 'DDT')
                self.assertEqual(recommendation_for('testair', 'SAMPLE JOHN')[0], ('SAMPLE','JOHN',''))
                self.assertTrue(airline_info('testair')['has_passport_expiry'])

        def test_registry_card_rows(self):
            from unittest.mock import patch
            import config
            from utils.airline_registry import airline_rows
            sample = {'label':'TEST AIR', 'codes':'ZZ', 'logo':'test.png', 'enabled':False}
            with patch.dict(config.AIRLINES, {'testair': sample}):
                rows = airline_rows(3)
                self.assertEqual([len(row) for row in rows], [3, 1])
                self.assertEqual(rows[1][0][0], 'testair')

        def test_registry_selection_fallback(self):
            from unittest.mock import patch
            import config
            from utils.airline_registry import default_airline, AirlineConfigError
            with patch.dict(config.AIRLINES, {'atlas': {**config.AIRLINES['atlas'], 'enabled':False}}):
                self.assertEqual(default_airline('atlas'), 'cargolux')
                self.assertEqual(default_airline('missing'), 'cargolux')
                self.assertEqual(default_airline('silkway'), 'silkway')
            with patch.dict(config.AIRLINES, {}, clear=True):
                with self.assertRaises(AirlineConfigError):
                    default_airline()

        def test_registry_disabled_and_invalid_handler(self):
            from unittest.mock import patch
            import config
            from parsers import extract_for
            from utils.airline_registry import prepare_airline, AirlineConfigError, default_airline
            sample = {'label':'TEST AIR', 'codes':'ZZ', 'logo':'test.png', 'enabled':False}
            with patch.dict(config.AIRLINES, {'testair':sample}, clear=True):
                self.assertEqual(default_airline(), 'testair')
                with self.assertRaises(AirlineConfigError):
                    extract_for('testair', b'example')
            with patch.dict(config.AIRLINES, {'testair': {**sample, 'enabled':True, 'parser':'parsers.atlas:no_such_function'}}):
                with self.assertRaises(AirlineConfigError):
                    prepare_airline('testair')

        def test_registry_preflight(self):
            from unittest.mock import patch
            from utils.airline_registry import prepare_airline
            # 추출기 최초 import 시 실제 참조 함수가 연결되도록 먼저 로딩합니다.
            prepare_airline('silkway')
            with patch('utils.data_loader.read_alpha2_codes') as check:
                prepare_airline('atlas')
                prepare_airline('cargolux')
                check.assert_not_called()
                prepare_airline('silkway')
                check.assert_called_once_with()

        def test_registry_names_and_warnings(self):
            from utils.name_parser import recommendation_for
            from utils.airline_registry import visible_warnings
            self.assertEqual(recommendation_for('cargolux', 'SAMPLE SECOND Alex')[0], ('SAMPLE SECOND','ALEX',''))
            self.assertEqual(recommendation_for('atlas', 'SAMPLE JOHN')[0], ('SAMPLE','JOHN',''))
            warnings = ['1행: 여권 만료일 미입력', '1행: First이름 공란 — 여권 대조 필요']
            self.assertEqual(visible_warnings('atlas', warnings), warnings)
            for key in ('cargolux','silkway'):
                self.assertEqual(visible_warnings(key, warnings), warnings[1:])

        def test_registry_ui_cards_and_state(self):
            from unittest.mock import MagicMock, patch
            import config
            from utils.ui import render_airline_cards, select_airline
            sample = {'label':'TEST AIR', 'codes':'ZZ', 'logo':'test.png', 'enabled':False}
            st = MagicMock()
            st.session_state = {'selected_airline':'removed', 'gd_edit_test':'old', 'document_key':'old'}
            st.columns.side_effect = lambda n: [MagicMock() for _ in range(n)]
            with patch.dict(config.AIRLINES, {'testair': sample}):
                self.assertEqual(render_airline_cards(st), 'atlas')
                self.assertEqual(st.button.call_count, 4)
                self.assertTrue(st.button.call_args_list[-1].kwargs['disabled'])
                self.assertNotIn('gd_edit_test', st.session_state)
                self.assertNotIn('document_key', st.session_state)
                st.session_state['gd_extraction'] = 'old'
                select_airline(st, 'silkway')
                self.assertNotIn('gd_extraction', st.session_state)
                self.assertEqual(st.session_state['selected_airline'], 'silkway')

        def test_pdf_error_categories(self):
            from unittest.mock import patch
            from pdfminer.pdfdocument import PDFEncryptionError
            from pdfminer.pdfparser import PDFSyntaxError
            from utils.airline_registry import AirlineConfigError
            from utils.error_handling import classify_pdf_error
            for error, expected in [(PDFEncryptionError(), 'password'),
                                    (PDFSyntaxError(), 'syntax'),
                                    (OSError(), 'io'), (AirlineConfigError(), 'config'),
                                    (CodeListError(), 'codes'), (ImportError(), 'dependency')]:
                self.assertEqual(classify_pdf_error(error), expected)
            with patch('utils.error_handling.report_unexpected') as report:
                self.assertEqual(classify_pdf_error(ValueError('synthetic')), 'internal')
                report.assert_called_once()

        def test_pdf_failure_retry_and_cache(self):
            from unittest.mock import MagicMock, patch
            from pdfminer.pdfparser import PDFSyntaxError
            from utils.ui import process_pdf, retry_pdf, clear_document_state
            st = MagicMock(); st.session_state = {'selected_airline': 'atlas', 'gd_pdf_upload_atlas_0': 'widget'}
            pdf = io.BytesIO(b'synthetic PDF')
            result = Extraction(self.df, candidates=1)
            with patch('utils.ui.extract_for', side_effect=[PDFSyntaxError('SYNTHETIC_PRIVATE'), result]) as extract:
                self.assertIsNone(process_pdf(st, 'atlas', pdf))
                self.assertEqual(st.session_state['gd_pdf_error'], 'syntax')
                self.assertNotIn('SYNTHETIC_PRIVATE', str(st.error.call_args))
                self.assertIsNone(process_pdf(st, 'atlas', pdf))
                self.assertEqual(extract.call_count, 1)
                retry_pdf(st.session_state)
                self.assertNotIn('gd_pdf_error', st.session_state)
                self.assertIs(process_pdf(st, 'atlas', pdf)[0], result)
                self.assertIs(process_pdf(st, 'atlas', pdf)[0], result)
                self.assertEqual(extract.call_count, 2)
                clear_document_state(st.session_state)
                self.assertNotIn('gd_extraction', st.session_state)
                self.assertIn('gd_pdf_upload_atlas_0', st.session_state)

        def test_pdf_new_document_resets_failure_and_edits(self):
            from unittest.mock import MagicMock, patch
            from utils.ui import process_pdf, select_airline
            st = MagicMock(); st.session_state = {'selected_airline': 'atlas'}
            result = Extraction(self.df, candidates=1)
            with patch('utils.ui.extract_for', side_effect=[OSError(), result]) as extract:
                self.assertIsNone(process_pdf(st, 'atlas', io.BytesIO(b'one')))
                st.session_state['gd_edit_state_old'] = 'old'
                self.assertIs(process_pdf(st, 'atlas', io.BytesIO(b'two'))[0], result)
                self.assertNotIn('gd_pdf_error', st.session_state)
                self.assertNotIn('gd_edit_state_old', st.session_state)
                self.assertEqual(extract.call_count, 2)
            st.session_state['gd_pdf_error'] = 'io'
            select_airline(st, 'silkway')
            self.assertNotIn('gd_pdf_error', st.session_state)
            self.assertNotIn('gd_extraction', st.session_state)

        def test_pdf_blockers_stop_pipeline(self):
            from unittest.mock import MagicMock, patch
            from utils.ui import process_pdf
            st = MagicMock(); st.session_state = {}
            with patch('utils.ui.extract_for', return_value=Extraction(self.df, blockers=['synthetic blocker'])):
                self.assertIsNone(process_pdf(st, 'atlas', io.BytesIO(b'blocked')))
            st.error.assert_called_once_with('synthetic blocker')
            st.button.assert_not_called()

        def test_log_does_not_include_exception_message(self):
            from utils.error_handling import classify_pdf_error
            try:
                raise RuntimeError('SYNTHETIC_PRIVATE_VALUE')
            except RuntimeError as exc:
                with self.assertLogs('utils.error_handling', level='WARNING') as logs:
                    self.assertEqual(classify_pdf_error(exc), 'internal')
                output = '\n'.join(logs.output)
                self.assertIn('RuntimeError', output)
                self.assertNotIn('SYNTHETIC_PRIVATE_VALUE', output)

        def test_logo_cache_and_fallback(self):
            from tempfile import TemporaryDirectory
            from pathlib import Path
            from utils.ui import logo_html, load_logo_base64
            with TemporaryDirectory() as d:
                path = Path(d) / 'logo.png'
                self.assertEqual(logo_html(path, 'A & B', 150, 80), '<strong>A &amp; B</strong>')
                path.write_bytes(b'first')
                load_logo_base64.cache_clear()
                a = logo_html(path, 'A', 150, 80)
                self.assertEqual(a, logo_html(path, 'A', 150, 80))
                self.assertEqual(load_logo_base64.cache_info().hits, 1)
                path.write_bytes(b'second longer')
                self.assertNotEqual(a, logo_html(path, 'A', 150, 80))
                self.assertEqual(load_logo_base64.cache_info().misses, 2)
                load_logo_base64.cache_clear()

        def test_download_error_disables_button(self):
            from unittest.mock import MagicMock, patch
            from utils.ui import render_download
            st = MagicMock()
            with patch('utils.ui.export_apis', return_value=b'synthetic bytes'), patch('utils.ui.output_filename', side_effect=ValueError('test')):
                with self.assertLogs('utils.error_handling', level='WARNING'):
                    render_download(st, Extraction(self.df), self.df, 1, [], True, 'sample')
            self.assertTrue(st.download_button.call_args.kwargs['disabled'])
            self.assertEqual(st.download_button.call_args.kwargs['data'], b'')

        def test_main_stops_without_pdf(self):
            import sys
            from unittest.mock import MagicMock, patch
            from utils import ui
            fake = MagicMock()
            with patch.dict(sys.modules, {'streamlit': fake}), \
                 patch.object(ui, 'configure_page'), patch.object(ui, 'render_header'), \
                 patch.object(ui, 'prepare_workspace', return_value=('atlas', {}, set(), set())), \
                 patch.object(ui, 'render_upload', return_value=None), \
                 patch.object(ui, 'process_pdf') as process, patch.object(ui, 'render_download') as download:
                ui.main()
                process.assert_not_called()
                download.assert_not_called()

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(APISChecks)
    return unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful()
