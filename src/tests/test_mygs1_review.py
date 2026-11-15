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
            self.assertEqual(saved['MyGS1 Review']['B2'].value, 6)
            self.assertEqual(saved['MyGS1 Review']['F2'].value, 'Unsupported symbols')
            self.assertEqual(saved['MyGS1 Issues']['C3'].value, '\ufeffRow Number ')
            self.assertIsNone(saved['Ready to Upload']['A6'].value)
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
            self.assertEqual(saved['Ready to Upload']['A6'].value, '062200002')
            self.assertEqual(saved['Ready to Upload']['B6'].value, 'Unaffected product')
            self.assertEqual(saved['Ready to Upload']['A7'].value, '062200003')
            self.assertEqual(saved['Barcodes']['A5'].value, 'Example')
            self.assertEqual(result.ready, 2)
            issues = saved['MyGS1 Issue']
            self.assertEqual(issues['A6'].value, '062200001')
            self.assertIsNone(issues['A7'].value)
            self.assertEqual(issues['O1'].value, 'Errors')
            self.assertEqual(issues['O6'].value, 'Column Name: Name, Barcode; Error Type: Unsupported symbols, Invalid')
            self.assertEqual(issues['A5'].value, 'Example')
            self.assertEqual(saved['Barcodes']['A6'].value, '062200001')
            self.assertEqual(saved['Lookup']['A1'].value, 'Keep me')
            self.assertEqual(saved['MyGS1 Issues']['E1'].value, '1 Invalid Lines')
            review = saved['MyGS1 Review']
            self.assertEqual(review['G2'].value, '062200001')
            self.assertEqual(review['G3'].value, '062200001')
            self.assertEqual(review['G2'].number_format, '@')
            self.assertEqual(review['C5'].value, 'Unmatched row')
            saved.close()
            self.assertEqual(hashes, [hashlib.sha256(p.read_bytes()).digest() for p in (ready, report)])
            with self.assertRaises(ValueError):
                create_review(ready, report, ready)
            with self.assertRaises(ValueError):
                create_review(ready, report, output)

    def test_column_o_conflict_does_not_overwrite(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.cell(1, 15, 'Image URL')
            book.active.cell(6, 1, '6220001')
            book.save(root / 'ready.xlsx')
            book.close()
            book = Workbook()
            book.active.append(HEADERS)
            book.active.append([6, 1, 'Name', 'Invalid'])
            book.save(root / 'report.xlsx')
            book.close()
            with self.assertRaisesRegex(ValueError, 'Column O already contains'):
                create_review(root / 'ready.xlsx', root / 'report.xlsx', root / 'out.xlsx')
            self.assertFalse((root / 'out.xlsx').exists())

    def test_real_import_template_headers_and_dropdowns(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            template = Path(__file__).resolve().parents[1] / 'Reference' / 'Import General.xlsx'
            book = load_workbook(template)
            source = book['Barcodes']
            metadata = [[cell.value for cell in row] for row in source.iter_rows(max_row=5, max_col=14)]
            validation_count = len(source.data_validations.dataValidation)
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
            for name in ('Ready to Upload', 'MyGS1 Issue'):
                sheet = saved[name]
                self.assertEqual([[cell.value for cell in row] for row in sheet.iter_rows(max_row=5, max_col=14)], metadata)
                self.assertEqual(len(sheet.data_validations.dataValidation), validation_count)
            self.assertEqual(saved['Ready to Upload']['C6'].value, 'Ready product')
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
            affected = {row[1] for row in saved['MyGS1 Review'].iter_rows(min_row=2, values_only=True)
                        if row[2] == 'Matched'}
            remaining = [row[0] for row in saved['Ready to Upload'].iter_rows(min_row=6, values_only=True)
                         if row[0] is not None]
            self.assertEqual(remaining, [str(6220000000000 + row) for row in range(6, 200)
                                         if row not in affected])
            self.assertEqual(result.ready + result.matched, 194)
            saved.close()


if __name__ == '__main__':
    unittest.main()
