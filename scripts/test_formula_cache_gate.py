#!/usr/bin/env python3
"""公式、缓存及46期真实工作簿回归；所有实现均从生产模块导入。"""
from __future__ import annotations

import os

import re
import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from lib.workbook_compare import (
    compare_workbooks,
    float_tail_candidate,
    formula_references,
    numeric_representation_difference,
    normalize_cell_value,
    trace_cache_difference,
)
from quality_gate import build_reference_diagnostic, cache_ratio_violations, formula_fingerprint

REFERENCE_46 = Path(os.environ.get(
    'MRW_REFERENCE_46',
    '并购周报基础数据-2026年第46期-20261115至20261121/'
    '0、并购周报基础数据-2026年第46期_20261115至20261121.xlsx',
))
CURRENT_46 = Path('/tmp/bldH/0、并购周报基础数据-2026年第46期_20261115至20261121.xlsx')


def set_cached_values(path: Path, values: dict[str, object]) -> None:
    """Only edit test copies: inject <v> values while retaining formula definitions."""
    temporary = path.with_suffix('.cache-tmp.xlsx')
    with ZipFile(path) as source, ZipFile(temporary, 'w', ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename.startswith('xl/worksheets/sheet') and info.filename.endswith('.xml'):
                text = data.decode('utf-8')
                for coordinate, value in values.items():
                    pattern = rf'(<c\b[^>]*\br="{coordinate}"[^>]*>)(.*?)(</c>)'
                    match = re.search(pattern, text, flags=re.S)
                    if not match:
                        continue
                    body = re.sub(r'<v(?:\s[^>]*)?>.*?</v>|<v\s*/>', '', match.group(2), flags=re.S)
                    body += '<v></v>' if value is None else f'<v>{value}</v>'
                    text = text[:match.start()] + match.group(1) + body + match.group(3) + text[match.end():]
                data = text.encode('utf-8')
            target.writestr(info, data)
    temporary.replace(path)


class TechnicalClassificationTests(unittest.TestCase):
    def test_array_formula_and_plain_formula_have_separate_layers(self):
        array = ArrayFormula(ref='A2:A3', text='=SUM(B2:B3)')
        self.assertNotEqual(normalize_cell_value(array), normalize_cell_value(array.text))
        with tempfile.TemporaryDirectory() as directory:
            reference, current = Path(directory) / 'ref.xlsx', Path(directory) / 'cur.xlsx'
            for path, value in ((reference, array), (current, array.text)):
                workbook = Workbook()
                workbook.active['A1'] = value
                workbook.save(path)
            result = compare_workbooks(reference, current, trace_cache=False)['totals']
            self.assertEqual(result['raw_diff'], 1)
            self.assertEqual(result['array_formula_representation_diff'], 1)
            self.assertEqual(result['formula_diff'], 0)

    def test_numeric_representation_and_float_tail_are_not_business_verdicts(self):
        self.assertTrue(numeric_representation_difference(34455.99, '34,455.99'))
        self.assertFalse(numeric_representation_difference(1.0, 1.0000000000000002))
        self.assertTrue(float_tail_candidate(1.0000000000000002, 1))
        self.assertFalse(float_tail_candidate(1.01, 1))

    def test_static_formula_references_and_dynamic_limit(self):
        refs, limits = formula_references('=SUM(A1:A2)+INDIRECT("B1")', 'Sheet1')
        self.assertEqual(refs, [{'sheet': 'Sheet1', 'range': 'A1:A2'}])
        self.assertTrue(any('INDIRECT' in item for item in limits))


class CacheTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self):
        self.temporary.cleanup()

    def make_pair(self):
        reference, current = self.root / 'ref.xlsx', self.root / 'cur.xlsx'
        for path in (reference, current):
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Data'
            sheet['H1'] = 8
            sheet['I1'] = 9
            sheet['I2'] = '=I1+H1'
            workbook.save(path)
        return reference, current

    def test_same_formula_cache_18_17_traces_to_input(self):
        reference, current = self.make_pair()
        set_cached_values(reference, {'I2': 18})
        set_cached_values(current, {'I2': 17})
        current_book = load_workbook(current)
        current_book['Data']['H1'] = 7
        current_book.save(current)
        set_cached_values(current, {'I2': 17})
        books = {path.name: {mode: load_workbook(path, data_only=mode)
                            for mode in (False, True)} for path in (reference, current)}
        try:
            result = trace_cache_difference(books['ref.xlsx'][False], books['cur.xlsx'][False],
                                            books['ref.xlsx'][True], books['cur.xlsx'][True], 'Data', 'I2')
        finally:
            for pair in books.values():
                for book in pair.values():
                    book.close()
        self.assertEqual(result['attribution'], '上游输入不同')
        self.assertEqual(result['terminal_input_difference_count'], 1)
        self.assertEqual(result['terminal_input_differences'][0]['cell'], 'Data!H1')

    def test_no_header_sheets_keep_formula_and_cache_layers(self):
        reference, current = self.root / 'ref.xlsx', self.root / 'cur.xlsx'
        for path in (reference, current):
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'NO_HEADER'
            sheet.append([1, 2])
            sheet.append(['=A1+B1', 'same'])
            workbook.save(path)
        set_cached_values(reference, {'A2': 3})
        set_cached_values(current, {'A2': 3.0000000000000004})
        result = compare_workbooks(reference, current)['sheets']['NO_HEADER']
        self.assertEqual(result['key_type'], 'NO_ENTITY_HEADER')
        self.assertEqual(result['formula_diff'], 0)
        self.assertEqual(result['cache_diff'], 1)
        self.assertEqual(result['float_tail_candidates'], 1)
        self.assertEqual(result['cache_attribution'][0]['attribution'], '同公式依赖缓存一致但根缓存不同')

    def test_cache_ratio_empty_previous_is_regression_not_inherited(self):
        result = cache_ratio_violations({'xlsx_0/Data': {'formula': 20, 'cached': 17}}, {})
        self.assertEqual(result[0]['kind'], 'regressed')
        inherited = cache_ratio_violations(
            {'xlsx_0/Data': {'formula': 20, 'cached': 17}},
            {'xlsx_0/Data': {'formula': 20, 'cached': 17}})
        self.assertEqual(inherited[0]['kind'], 'inherited')

    def test_empty_workbook_fingerprint_is_explicit(self):
        errors, missing, failures, stats = formula_fingerprint([])
        self.assertEqual((errors, missing, failures, stats), (set(), set(), [], {}))

    def test_reference_mapping_error_is_reported(self):
        reference = self.root / 'unknown.xlsx'
        Workbook().save(reference)
        for name in ('0、a.xlsx', '1、b.xlsx'):
            Workbook().save(self.root / name)
        files = [self.root / '0、a.xlsx', self.root / '1、b.xlsx']
        result = build_reference_diagnostic(reference, files, {})
        self.assertIsNone(result['comparison'])
        self.assertTrue(result['scan_errors'])


@unittest.skipUnless(REFERENCE_46.is_file() and CURRENT_46.is_file(), '46期固定回归样本不在本机')
class RealPeriod46Tests(unittest.TestCase):
    def test_real_period_46_four_layer_totals(self):
        result = compare_workbooks(str(REFERENCE_46), str(CURRENT_46))
        totals = result['totals']
        self.assertEqual(len(result['sheets']), 42)
        self.assertEqual(totals['formula_diff'], 83)
        self.assertEqual(totals['cache_diff'], 607)
        self.assertEqual(totals['array_formula_representation_diff'], 58)
        self.assertEqual(totals['raw_union'], 19664)
        self.assertEqual(totals['only_reference'], 73)
        self.assertEqual(totals['only_current'], 14)
        self.assertEqual(totals['raw_both'], 19577)
        self.assertEqual(totals['raw_diff'], 141)
        no_header = [name for name, sheet in result['sheets'].items()
                     if sheet['key_type'] == 'NO_ENTITY_HEADER']
        # Enhanced header recognition covers all 31 sheets without entity headers.
        self.assertEqual(len(no_header), 31)
        self.assertEqual(totals['no_entity_header_all_sheets'], 31)
        self.assertEqual(len(result['no_entity_header_inventory']), 31)
        self.assertEqual(set(no_header),
                         {row['sheet'] for row in result['no_entity_header_inventory']})

        # Fixed historical diagnostic subset: five separator pages, contents,
        # and four first-disclosure sheets. It is neither the full census nor
        # the clean-cache subset.
        legacy_diagnostic = [
            '基础数据（含各板块）>>>', 'A.沪主板>>>', 'B.深主板>>>',
            'C.科创板>>>', 'D.创业板>>>', '目录',
            '一、首次披露-沪主板', '一、首次披露-深主板',
            '四、首次披露-科创板', '四、首次披露-创业板',
        ]
        self.assertTrue(set(legacy_diagnostic).issubset(no_header))
        legacy = [result['sheets'][name] for name in legacy_diagnostic]
        self.assertEqual(sum(sheet['raw_union'] for sheet in legacy), 1055)
        self.assertEqual(sum(sheet['raw_diff'] for sheet in legacy), 0)
        self.assertEqual(sum(sheet['cache_diff'] for sheet in legacy), 23)

        self.assertEqual(len(result['no_entity_header_clean_reference_sheets']), 11)
        self.assertEqual(totals['no_entity_header_sheets'], 11)
        for sheet in result['sheets'].values():
            for key in ('header_row', 'current_header_row', 'rows', 'current_rows'):
                self.assertNotIn(key, totals)
                self.assertIn(key, sheet)
        self.assertNotIn('key_type', totals)
        self.assertEqual(totals['row_gap'], [3, 2])
        self.assertEqual(totals['entity_mismatch'], 1)
        self.assertEqual(totals['missing_required_fields'], 14)


if __name__ == '__main__':
    unittest.main(verbosity=2)
