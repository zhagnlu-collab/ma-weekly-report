#!/usr/bin/env python3
"""主体键、整行契约与跨表迁移回归；直接调用生产实现。"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from lib.workbook_compare import (
    compare_entity_rows,
    cross_sheet_migration_candidates,
    normalize_date,
    read_entity_rows,
)


class EntityRowContractTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.reference_book = Workbook()
        self.current_book = Workbook()
        self.reference = self.reference_book.active
        self.current = self.current_book.active
        self.reference.title = self.current.title = 'Data'

    def tearDown(self):
        self.temporary.cleanup()

    def report(self):
        return compare_entity_rows(self.reference, self.current)

    def test_row_order_swap_is_moved_not_missing_or_extra(self):
        for sheet, rows in (
            (self.reference, [('300275', '梅安森', '事件A'), ('300916', '金雷股份', '事件B')]),
            (self.current, [('300916', '金雷股份', '事件B'), ('300275', '梅安森', '事件A')])):
            sheet.append(['代码', '公司简称', '事项', '金额'])
            for row in rows:
                sheet.append([*row, 1])
        result = self.report()
        self.assertEqual((result['row_missing'], result['row_extra']), ([], []))
        self.assertEqual(len(result['row_moved']), 2)
        self.assertEqual(result['entity_mismatch'], [])

    def test_same_coordinate_different_entity_is_mismatch(self):
        for sheet, company in ((self.reference, '银河微电'), (self.current, '联泰环保')):
            sheet.append(['代码', '公司简称', '事项', '日期'])
            sheet.append(['688689', company, '发行股份购买资产', '2026-11-19'])
        result = self.report()
        self.assertEqual(len(result['entity_mismatch']), 1)
        self.assertEqual(result['entity_mismatch'][0]['row'], 2)

    def test_same_coordinate_code_and_company_replacement_is_mismatch(self):
        for sheet, code, company in (
                (self.reference, '688689', '银河微电'),
                (self.current, '603797', '联泰环保')):
            sheet.append(['代码', '公司简称', '事项', '日期'])
            sheet.append([code, company, '发行股份购买资产', '2026-11-19'])
        result = self.report()
        self.assertEqual(len(result['entity_mismatch']), 1)
        self.assertEqual(result['entity_mismatch'][0]['row'], 2)
        self.assertEqual(result['entity_mismatch'][0]['reference']['code'], '688689')
        self.assertEqual(result['entity_mismatch'][0]['current']['code'], '603797')
        self.assertEqual(len(result['row_missing']), 1)
        self.assertEqual(len(result['row_extra']), 1)

    def test_cross_sheet_migration_is_candidate_only(self):
        self.reference.append(['代码', '公司简称', '事项'])
        self.reference.append(['300069', '金利华电', '终止'])
        self.current.append(['代码', '公司简称', '事项'])
        missing_report = {'沪深北交易所首次披露': self.report()}
        other = self.current_book.create_sheet('10、IPO终止')
        other.append(['代码', '公司简称', '事项'])
        other.append(['300069', '金利华电', '终止'])
        tables = {
            '沪深北交易所首次披露': read_entity_rows(self.current),
            '10、IPO终止': read_entity_rows(other),
        }
        result = cross_sheet_migration_candidates(tables, missing_report)
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]['type'], 'CROSS_SHEET_MIGRATION_CANDIDATE')
        self.assertEqual(result[0]['current_candidates'][0]['sheet'], '10、IPO终止')

    def test_new_row_reference_populated_fields_are_required(self):
        for sheet, populated in ((self.reference, True), (self.current, False)):
            sheet.append(['代码', '公司简称', '事项', '交易作价', '独立财务顾问'])
            sheet.append(['600837', '东吴证券', '提交注册',
                          *(('123.45', '国泰海通') if populated else (None, None))])
        result = self.report()
        self.assertEqual(result['row_missing'], [])
        self.assertEqual({row['field'] for row in result['missing_required_fields']},
                         {'交易作价', '独立财务顾问'})

    def test_same_code_and_date_different_events_stay_distinct(self):
        for sheet in (self.reference, self.current):
            sheet.append(['代码', '公司简称', '事项', '公告日期'])
            sheet.append(['000001', '甲公司', '首次披露', '2026/11/18'])
            sheet.append(['000001', '甲公司', '终止', '2026-11-18'])
        result = self.report()
        self.assertEqual((result['row_missing'], result['row_extra'], result['duplicate_keys']),
                         ([], [], []))

    def test_explicit_date_formats_normalise_but_malformed_text_survives(self):
        self.assertEqual(normalize_date('2026/11/18'), '2026-11-18')
        self.assertEqual(normalize_date('2026年11月18日'), '2026-11-18')
        self.assertEqual(normalize_date('20266/11/17'), '20266/11/17')
        self.assertEqual(normalize_date('202/11/20'), '202/11/20')

    def test_missing_columns_and_no_header_are_explicit(self):
        self.reference.append(['代码', '公司简称', '事项', '金额'])
        self.reference.append(['000001', '甲公司', '首次披露', 1])
        self.current.append(['代码', '公司简称', '事项'])
        self.current.append(['000001', '甲公司', '首次披露'])
        self.assertEqual(self.report()['missing_columns'], ['金额'])
        blank_a, blank_b = self.reference_book.create_sheet('BlankA'), self.current_book.create_sheet('BlankB')
        blank_a['A1'] = blank_b['A1'] = 1
        result = compare_entity_rows(blank_a, blank_b)
        self.assertEqual(result['key_type'], 'NO_ENTITY_HEADER')
        self.assertEqual(result['missing_columns'], [])

    def test_second_row_entity_header_is_recognised(self):
        for sheet in (self.reference, self.current):
            sheet.append(['重组委通过'])
            sheet.append(['代码', '公司简称', '事项'])
            sheet.append(['000001', '甲公司', '过会'])
        result = self.report()
        self.assertEqual(result['key_type'], 'CODE+ENTITY+EVENT')
        self.assertEqual(read_entity_rows(self.reference)['header_row'], 2)
        self.assertEqual(result['row_missing'], [])

    def test_late_header_after_instructions_is_recognised(self):
        for sheet in (self.reference, self.current):
            sheet.append(['审核通过'])
            sheet.append(['说明：以下为项目明细'])
            for _ in range(9):
                sheet.append([])
            sheet.append(['代码', '公司简称', '事项', '公告日期'])
            sheet.append(['688072', '拓荆科技', '过会', '2026-11-21'])
        result = self.report()
        table = read_entity_rows(self.reference)
        self.assertEqual(table['header_row'], 12)
        self.assertEqual(table['rows'][0]['company'], '拓荆科技')
        self.assertEqual((result['row_missing'], result['row_extra']), ([], []))

    def test_parallel_header_blocks_are_not_stitched(self):
        sheet = self.reference
        sheet['B3'] = '公司简称'
        sheet['G3'] = '公司简称'
        sheet['B4'] = '甲公司'
        sheet['G4'] = '乙公司'
        table = read_entity_rows(sheet)
        self.assertEqual(table['header_row'], 3)
        self.assertEqual(table['name_col'], 2)
        self.assertEqual([row['company'] for row in table['rows']], ['甲公司'])

    def test_empty_first_block_falls_through_to_populated_block(self):
        sheet = self.reference
        sheet['B2'] = '公司简称'
        sheet['G5'] = '公司简称'
        sheet['G6'] = '乙公司'
        table = read_entity_rows(sheet)
        self.assertEqual(table['header_row'], 5)
        self.assertEqual(table['name_col'], 7)
        self.assertEqual([row['company'] for row in table['rows']], ['乙公司'])

    def test_adviser_summary_and_generic_name_are_not_entity_rows(self):
        sheet = self.reference
        sheet['A3'] = '独立财务顾问'
        sheet['B3'] = '上市公司'
        sheet['A4'] = '华创证券'
        sheet['B4'] = '2'
        sheet['A5'] = '中信建投证券'
        sheet['B5'] = '1'
        self.assertEqual(read_entity_rows(sheet)['rows'], [])
        other = self.current
        other.append(['名称', '项目数'])
        other.append(['沪主板', 8])
        self.assertEqual(read_entity_rows(other)['rows'], [])
        self.assertEqual(compare_entity_rows(sheet, other)['key_type'], 'NO_ENTITY_HEADER')


if __name__ == '__main__':
    unittest.main(verbosity=2)
