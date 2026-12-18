import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

import openpyxl
import rept_report as report


class ProductionHistoryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def card(self, count=6, rept=10, invalid_latest=False):
        path = self.root / 'PART.xlsx'
        wb = openpyxl.Workbook()
        ws = wb.active
        ws['A2'] = 'Component cost 12.50'
        ws['K3'], ws['K4'], ws['K5'] = rept, 5, 5
        ws['I6'] = 10
        for i in range(count):
            row = 8 + i * 14
            ws.cell(row, 1, date(2026, 1, i + 1))
            ws.cell(row, 4, [100, 150, 500, 100, 10, 120][i])
            ws.cell(row + 11, 10, 'Total')
            if not (invalid_latest and i == count - 1):
                ws.cell(row + 11, 12, 20 + i)
        wb.save(path)
        wb.close()
        return path

    def test_last_five_pairing_and_inventory(self):
        record = report.read_card(self.card(), {}, [])
        self.assertEqual([r['cost'] for r in record['runs']], [25, 24, 23, 22, 21])
        self.assertEqual([r['qty'] for r in record['runs']], [120, 10, 100, 500, 150])
        self.assertEqual([r['date'] for r in record['runs']], [date(2026, 1, i) for i in (6, 5, 4, 3, 2)])
        self.assertEqual((record['net'], record['group']), (10, 0))

    def test_zero_to_two_runs(self):
        for count in range(3):
            with self.subTest(count=count):
                record = report.read_card(self.card(count=count, rept=0), {}, [])
                self.assertEqual(len(record['runs']), count)

    def test_blank_k3_even_with_include_all(self):
        path = self.card(rept=None)
        issues = []
        record = report.read_card(path, {'include_all': True}, issues)
        self.assertEqual(record['runs'], [])
        self.assertIsNone(record['total'])
        self.assertFalse(any('TOTAL' in message for _, _, message in issues))
        self.assertIsNone(report.read_card(path, {}, []))

    def test_missing_cost_does_not_replace_latest_run(self):
        issues = []
        record = report.read_card(self.card(invalid_latest=True), {}, issues)
        self.assertIsNone(record['total'])
        self.assertEqual(record['runs'][0]['qty'], 120)
        self.assertTrue(any('Run 1' in message and 'column L' in message for _, _, message in issues))

    def test_quantity_anchor_ignores_later_date_updates(self):
        path = self.card(count=1)
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        ws['A12'] = date(2026, 1, 20)
        ws['A18'] = date(2026, 1, 25)
        ws['A19'] = date(2026, 2, 1)
        ws['D19'] = 999
        wb.save(path)
        wb.close()
        record = report.read_card(path, {}, [])
        self.assertEqual(record['runs'][0]['date'], date(2026, 1, 1))
        self.assertEqual(record['runs'][0]['qty'], 100)

    def test_quantity_row_missing_date_does_not_fall_back(self):
        path = self.card(count=1)
        wb = openpyxl.load_workbook(path)
        wb.active['D12'] = 0
        wb.save(path)
        wb.close()
        issues = []
        record = report.read_card(path, {}, issues)
        self.assertEqual(record['runs'][0]['qty'], 0)
        self.assertIsNone(record['runs'][0]['date'])
        self.assertTrue(any('Run 1' in message and 'date' in message for _, _, message in issues))

    def test_no_quantity_leaves_run_quantity_and_date_blank(self):
        path = self.card(count=1)
        wb = openpyxl.load_workbook(path)
        wb.active['D8'] = None
        wb.save(path)
        wb.close()
        record = report.read_card(path, {}, [])
        self.assertEqual(record['runs'][0]['cost'], 20)
        self.assertIsNone(record['runs'][0]['qty'])
        self.assertIsNone(record['runs'][0]['date'])

    def test_report_title_and_repeated_run(self):
        self.card(count=1)
        class Clock(report.datetime):
            @classmethod
            def now(cls):
                return cls(2026, 12, 18, 9, 4)
        with patch.object(report, 'APP_DIR', self.root), patch.object(report, 'datetime', Clock):
            first, _, _ = report.build_report(self.root)
            second, _, summary = report.build_report(self.root)
        self.assertEqual(first.name, 'RePt Report 12-18-2026 09-04.xlsx')
        self.assertEqual(second.name, 'RePt Report 12-18-2026 09-04 (2).xlsx')
        self.assertIn('Files found: 1 |', summary)
        wb = openpyxl.load_workbook(first)
        self.addCleanup(wb.close)
        self.assertEqual(wb.properties.title, 'RePt Report 12-18-2026 09:04')

    def test_output_columns_formats_and_highlighting(self):
        self.card(count=2)
        with patch.object(report, 'APP_DIR', self.root):
            output, _, _ = report.build_report(self.root)
        wb = openpyxl.load_workbook(output)
        self.addCleanup(wb.close)
        ws = wb.active
        self.assertEqual(ws.max_column, 28)
        self.assertEqual(ws.auto_filter.ref, 'A1:AB2')
        self.assertEqual([ws.cell(2, c).value for c in (12, 13, 15, 16, 18, 19)],
                         [12.5, 125, 150, 21, 100, 20])
        self.assertTrue(all(ws.cell(2, c).value is None for c in range(20, 29)))
        for run in range(5):
            start = 14 + 3 * run
            self.assertEqual([ws.cell(1, start + offset).value for offset in range(3)],
                             [f'Run {run + 1}\n{field}' for field in ('Date', 'Quantity', 'Piece Cost')])
            self.assertEqual(ws.cell(2, start).number_format, 'mm/dd/yy')
            self.assertEqual(ws.cell(2, start + 1).number_format, '#,##0')
            self.assertEqual(ws.cell(2, start + 2).number_format, '#,##0.00########')
        self.assertEqual(ws['N2'].value.date(), date(2026, 1, 2))
        self.assertEqual(ws['Q2'].value.date(), date(2026, 1, 1))
        self.assertEqual(ws['AB2'].fill.fgColor.rgb, '00FFFF00')
        self.assertEqual(ws.freeze_panes, 'A2')
        self.assertTrue(all(cell.alignment.wrap_text for cell in ws[1]))
        for row in ws.iter_rows(min_col=10, max_col=28):
            for cell in row:
                self.assertEqual(cell.alignment.horizontal, 'center')
                if cell.column in (14, 17, 20, 23, 26):
                    self.assertEqual(cell.border.left.style, 'thick')
        for column in range(14, 29):
            letter = openpyxl.utils.get_column_letter(column)
            self.assertEqual(ws.column_dimensions[letter].width, 12.33)


if __name__ == '__main__':
    unittest.main()
