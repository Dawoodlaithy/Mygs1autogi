import hashlib
import unittest
from openpyxl import Workbook, load_workbook
from converter.config import SOURCE_HEADERS
from converter.modes import pharma
from converter.mygs1_review import create_review, parse_pasted_errors, HEADERS
from test_mygs1_review import TemporaryDirectory


GTINS = '6222006503567,6222006504298,6222006504304,6222006504441,6222006504458,6222006504465,6222006504472,6222006504489,6222006504496,6222006504502,6222006504519,6222006504526,6222006504151,6222006504144,6222006504137,6222006504250,6222006504045,6222006504212,6222006504229,6222006504236'.split(',')


class UploadActionTests(unittest.TestCase):
    def test_missing_database_gtins_return_to_normal_template_all_families(self):
        for family in ('general', 'md', 'pharma'):
            with self.subTest(family=family), TemporaryDirectory() as root:
                ready = root / 'submitted.xlsx'
                book = Workbook()
                sheet = book.active
                sheet.title = 'Barcodes'
                headers = list(pharma.HEADERS) if family == 'pharma' else list(SOURCE_HEADERS)
                sheet.append(headers)
                sheet.cell(5, 1, 'Examples')
                for row, gtin in enumerate(GTINS, 6):
                    sheet.cell(row, 2, gtin).number_format = '@'
                    sheet.cell(row, 4, 'Brand')
                    if family == 'pharma':
                        sheet.cell(row, 22, 'pack information')
                book.save(ready)
                book.close()
                digest = hashlib.sha256(ready.read_bytes()).digest()
                pasted = '\t'.join(HEADERS) + '\t21 Invalid Lines\n\t1\tProduct Barcode\tProduct barcode not existed in database ' + ', '.join(GTINS)
                entries = parse_pasted_errors(pasted)
                result = create_review(ready, None, root / 'errors.xlsx', entries=entries,
                                       clean_output_path=root / 'clean.xlsx', strict_rows=True, name_by_error=True)
                self.assertIsNone(result.path)
                self.assertEqual((result.errors, result.matched, result.ready, result.upload), (0, 0, 20, 20))
                self.assertEqual(result.clean_path.name, 'Upload_20.xlsx')
                self.assertEqual(len(list(root.glob('*.xlsx'))), 2)
                saved = load_workbook(result.clean_path)
                self.assertEqual(saved.sheetnames, ['Barcodes'])
                self.assertEqual([cell.value for cell in saved.active[1]], headers)
                self.assertEqual(saved.active.max_column, len(headers))
                self.assertEqual([saved.active.cell(row, 2).value for row in range(6, 26)], GTINS)
                self.assertNotEqual(saved.active['B6'].fill.fgColor.rgb, 'FFFFFF00')
                saved.close()
                self.assertEqual(hashlib.sha256(ready.read_bytes()).digest(), digest)
                result.clean_path.unlink()
                # A genuine error takes precedence over an Upload notification.
                entries.append(('6', 1, 'Product english brand name', 'Unsupported symbols'))
                result = create_review(ready, None, root / 'errors.xlsx', entries=entries,
                                       clean_output_path=root / 'clean.xlsx', strict_rows=True, name_by_error=True)
                self.assertEqual((result.matched, result.ready, result.upload, result.errors), (1, 19, 19, 1))
                self.assertEqual(result.path.name, 'Unsupported symbols_1.xlsx')
                saved = load_workbook(result.path)
                self.assertEqual(saved.active.cell(6, len(headers) + 1).value, 'Unsupported symbols')
                self.assertEqual(saved.active['D6'].fill.fgColor.rgb, 'FFFFFF00')
                saved.close()
                saved = load_workbook(result.clean_path)
                self.assertEqual(saved.active['B6'].value, GTINS[1])
                saved.close()

    def test_unknown_upload_gtin_does_not_create_files(self):
        with TemporaryDirectory() as root:
            ready = root / 'ready.xlsx'
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.cell(1, 2, 'Barcode')
            book.active.cell(6, 2, GTINS[0])
            book.save(ready)
            book.close()
            with self.assertRaisesRegex(ValueError, 'No files created'):
                create_review(ready, None, root / 'errors.xlsx', entries=[('', 1, 'Product Barcode',
                    'Product barcode not existed in database 00999999')], strict_rows=True, name_by_error=True)
            self.assertEqual(list(root.glob('*.xlsx')), [ready])
