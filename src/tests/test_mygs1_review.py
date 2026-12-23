import hashlib
from pathlib import Path
from contextlib import contextmanager
from uuid import uuid4
import shutil
import unittest

from openpyxl import Workbook, load_workbook

from converter.mygs1_review import HEADERS, create_review, report_layout


@contextmanager
def TemporaryDirectory():
    # Normal inherited Windows permissions; Python 3.14's private temp ACLs
    # are inaccessible to the restricted workspace runner.
    folder = Path(__file__).resolve().parents[1] / '.cache' / ('review-' + uuid4().hex)
    folder.mkdir(parents=True)
    try:
        yield folder
    finally:
        shutil.rmtree(folder)


class MyGS1ReviewTests(unittest.TestCase):
    def test_delayed_reordered_headers_and_whitespace(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.append(['Barcode'])
            book.active.cell(6, 1, '062200001')
            book.save(root / 'ready.xlsx')
            book.close()
            book = Workbook()
            book.active.title = 'Report'
            book.active.append(['MyGS1 returned errors'])
            book.active.append([])
            book.active.append([None, ' ERROR\u00a0TYPE\n', '\ufeffRow Number ', ' Column_Name ', 'Error Count'])
            book.active.append([None, 'Unsupported symbols', 6, 'Product arabic variant', 1])
            book.save(root / 'report.xlsx')
            book.close()
            result = create_review(root / 'ready.xlsx', root / 'report.xlsx', root / 'out.xlsx')
            self.assertEqual((result.matched, result.errors, result.unmatched), (1, 1, 0))
            saved = load_workbook(result.path)
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            self.assertIn('Unsupported symbols', saved['MyGS1 Issue']['B6'].value)
            self.assertEqual(result.ready, 0)
            saved.close()

    def test_reject_nonreport_and_ambiguous_tables(self):
        book = Workbook()
        book.active.append(['Barcode', 'Name'])
        with self.assertRaisesRegex(ValueError, 'returned issue report'):
            report_layout(book)
        book.active.append(HEADERS)
        book.create_sheet('Another report').append(HEADERS)
        with self.assertRaisesRegex(ValueError, 'Multiple'):
            report_layout(book)
        book.close()

    def test_actual_rows_multiple_errors_unmatched_and_sources_unchanged(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ready, report, output = [root / n for n in ('ready.xlsx', 'report.xlsx', 'review.xlsx')]
            book = Workbook()
            sheet = book.active
            sheet.title = 'Barcodes'
            sheet.append(['Barcode', 'Name'])
            sheet.cell(5, 1, 'Example')
            sheet.cell(6, 1, '062200001')
            sheet.cell(6, 2, 'Product')
            sheet.cell(6, 1).number_format = '@'
            sheet.cell(7, 1, '062200002')
            sheet.cell(7, 2, 'Unaffected product')
            sheet.cell(8, 1, '062200003')
            book.create_sheet('Lookup').append(['Keep me'])
            book.save(ready)
            book.close()
            book = Workbook()
            sheet = book.active
            sheet.append([*HEADERS, '1 Invalid Lines'])
            for row in [(6, 2, 'Name', 'Unsupported symbols'), (6, 2, 'Barcode', 'Invalid'), (6, 2, 'Name', 'Unsupported symbols'),
                        (999, 1, 'Name', 'Invalid'), (5, 1, 'Name', 'Example'),
                        ('bad', 1, 'Name', 'Invalid')]:
                sheet.append(row)
            book.save(report)
            book.close()
            hashes = [hashlib.sha256(p.read_bytes()).digest() for p in (ready, report)]
            result = create_review(ready, report, output)
            self.assertEqual((result.matched, result.unmatched, result.errors), (1, 3, 6))
            saved = load_workbook(output)
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            self.assertEqual(result.ready, 2)
            issues = saved['MyGS1 Issue']
            self.assertEqual(issues['A6'].value, '062200001')
            self.assertIsNone(issues['A7'].value)
            self.assertEqual(issues['C1'].value, 'Errors')
            self.assertEqual(issues['C6'].value, 'Column Name: Name, Barcode; Error Type: Unsupported symbols, Invalid')
            self.assertEqual(issues['A5'].value, 'Example')
            self.assertEqual(issues['A6'].number_format, '@')
            saved.close()
            self.assertEqual(hashes, [hashlib.sha256(p.read_bytes()).digest() for p in (ready, report)])
            with self.assertRaises(ValueError):
                create_review(ready, report, ready)
            with self.assertRaises(ValueError):
                create_review(ready, report, output)

    def test_errors_append_after_template_without_overwriting(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.cell(1, 15, 'Image URL')
            book.active.cell(1, 16, 'Product Status')
            book.active.cell(6, 15, 'https://example.com/product.jpg')
            book.active.cell(6, 16, 'active')
            book.active.cell(6, 8, 'Pipe \u00bd inch')
            book.active.cell(6, 1, '6220001')
            book.save(root / 'ready.xlsx')
            book.close()
            book = Workbook()
            book.active.append(HEADERS)
            book.active.append([6, 1, 'Name', 'Invalid'])
            book.save(root / 'report.xlsx')
            book.close()
            result = create_review(root / 'ready.xlsx', root / 'report.xlsx', root / 'out.xlsx')
            saved = load_workbook(result.path)
            for name in ('MyGS1 Issue',):
                self.assertEqual(saved[name]['O1'].value, 'Image URL')
                self.assertEqual(saved[name]['P1'].value, 'Product Status')
                self.assertEqual(saved[name]['O6'].value, 'https://example.com/product.jpg')
                self.assertEqual(saved[name]['P6'].value, 'active')
            self.assertEqual(saved['MyGS1 Issue']['H6'].value, 'Pipe 1/2 inch')
            self.assertEqual(saved['MyGS1 Issue']['Q1'].value, 'Errors')
            self.assertEqual(saved['MyGS1 Issue']['Q6'].value, 'Column Name: Name; Error Type: Invalid')
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            self.assertEqual(saved['MyGS1 Issue'].max_column, 17)
            saved.close()

    def test_missing_row_matches_only_unique_barcode(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook()
            sheet = book.active
            sheet.title = 'Barcodes'
            sheet.cell(1, 2, 'Barcode')
            for row, barcode in ((6, '06221381033812'), (7, '6221381033829'), (8, '6221381033829')):
                sheet.cell(row, 2, barcode)
            book.save(root / 'ready.xlsx')
            book.close()
            book = Workbook()
            book.active.append(HEADERS)
            for row, message in ((None, 'Already exists 06221381033812'),
                                 (None, 'Already exists 6221381033829'),
                                 (None, 'Already exists 9999999999999'),
                                 (999, 'Already exists 06221381033812')):
                book.active.append([row, 1, 'Product Barcode', message])
            book.save(root / 'report.xlsx')
            book.close()
            result = create_review(root / 'ready.xlsx', root / 'report.xlsx', root / 'out.xlsx')
            self.assertEqual((result.matched, result.unmatched, result.ready), (1, 3, 2))
            saved = load_workbook(result.path)
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            self.assertEqual(saved['MyGS1 Issue']['C6'].value,
                             'Column Name: Product Barcode; Error Type: Already exists 06221381033812')
            saved.close()

    def test_real_import_template_headers_and_dropdowns(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            template = Path(__file__).resolve().parents[1] / 'Reference' / 'Import General.xlsx'
            book = load_workbook(template)
            source = book['Barcodes']
            metadata = [[cell.value for cell in row] for row in source.iter_rows(max_row=5, max_col=14)]
            for row in source.iter_rows(min_row=6):
                for cell in row:
                    cell.value = None
            source.cell(6, 3, 'Issue product')
            source.cell(7, 3, 'Ready product')
            book.save(root / 'ready.xlsx')
            book.close()
            report = Workbook()
            report.active.append(HEADERS)
            report.active.append([6, 2, 'Brand Name', 'Invalid'])
            report.active.append([6, 2, 'Variant', 'Invalid'])
            report.save(root / 'report.xlsx')
            report.close()
            result = create_review(root / 'ready.xlsx', root / 'report.xlsx', root / 'out.xlsx')
            saved = load_workbook(result.path)
            for name in ('MyGS1 Issue',):
                sheet = saved[name]
                self.assertEqual([[cell.value for cell in row] for row in sheet.iter_rows(max_row=5, max_col=14)], metadata)
                self.assertTrue(all(rule.type != 'list' or str(rule.formula1 or '').startswith(chr(34))
                                    for rule in sheet.data_validations.dataValidation))
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            self.assertIsNone(saved['MyGS1 Issue']['C7'].value)
            self.assertEqual(saved['MyGS1 Issue']['C6'].value, 'Issue product')
            self.assertEqual(saved['MyGS1 Issue']['O6'].value, 'Column Name: Brand Name, Variant; Error Type: Invalid')
            saved.close()

    def test_bundled_report_template(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.append(['Barcode', 'Name'])
            for row in range(6, 200):
                book.active.cell(row, 1, str(6220000000000 + row))
            book.save(root / 'ready.xlsx')
            book.close()
            report = Path(__file__).resolve().parents[1] / 'Reference' / 'Mygs1 Issue sheet.xlsx'
            result = create_review(root / 'ready.xlsx', report, root / 'out.xlsx')
            self.assertGreater(result.errors, 0)
            self.assertGreater(result.matched, 0)
            saved = load_workbook(result.path)
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            affected = [row[0] for row in saved['MyGS1 Issue'].iter_rows(min_row=6, values_only=True)
                        if row[0] is not None]
            self.assertEqual(len(affected), result.matched)
            self.assertEqual(len(set(affected)), result.matched)
            self.assertEqual(result.ready + result.matched, 194)
            saved.close()


if __name__ == '__main__':
    unittest.main()
