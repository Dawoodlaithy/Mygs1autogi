import hashlib
from pathlib import Path
from contextlib import contextmanager
from uuid import uuid4
import shutil
import unittest

from openpyxl import Workbook, load_workbook

from converter.mygs1_review import HEADERS, create_review, report_layout, parse_pasted_errors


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
    def test_split_reports_preserve_comments_and_count_distinct_rows(self):
        with TemporaryDirectory() as root:
            book = Workbook()
            sheet = book.active
            sheet.title = 'Barcodes'
            sheet.append(['Barcode','Drug Registration Number','Product Type','Type'])
            sheet.cell(6,1,'00112233')
            sheet.cell(7,1,'00445566')
            ready = root/'ready.xlsx'
            book.save(ready)
            book.close()
            msg = 'Registration number and product type already using before by other company'
            barcode = 'Product barcode already exists in database 00112233, 00445566'
            entries = [('',1,'Product Barcode',barcode),(6,2,'Drug Type and Registration Number Uniqueness',msg),
                       (6,2,'Product Barcode',barcode)]
            result = create_review(ready,None,root/'errors.xlsx',entries=entries,name_by_error=True,strict_rows=True)
            self.assertEqual((result.matched,result.ready),(2,0))
            self.assertEqual([p.name for p in result.error_paths],
                             ['Barcode Already Exists_2.xlsx','Registration Conflict_1.xlsx'])
            for path,original,cols in zip(result.error_paths,(barcode,msg),[(1,),(2,3)]):
                saved = load_workbook(path)
                self.assertEqual(saved.active['E6'].comment.text,original)
                self.assertEqual(saved.active['E6'].value,path.stem.split('_')[0])
                for col in (1,2,3,4):
                    self.assertEqual(saved.active.cell(6,col).fill.patternType=='solid',col in cols)
                saved.close()

    def test_merged_error_cells_and_grouped_barcodes(self):
        header = '\t'.join(HEADERS) + '\t29 Invalid Lines\n'
        pasted = (header + '1\tProduct Barcode\tProduct barcode already exists in database 6221075070185, 6221075030271\n'
                  '71\t3\tProduct english trade name\tDuplicate trade name\n'
                  'Drug Type and Registration Number Uniqueness\tAlready used by another company\n'
                  '\t\tSKU\tInvalid SKU\n73\t1\tName\tInvalid')
        rows = parse_pasted_errors(pasted)
        self.assertEqual(parse_pasted_errors(pasted.replace('\n','\\\n')+'\\'),rows)
        self.assertEqual([r[:2] for r in rows], [('', '1'), ('71','3'), ('71','3'), ('71','3'), ('73','1')])
        for prefix in ('', '\t', '\t\t', '71\t', '71\t\t', '\t2\t', '71\t2\t'):
            with self.subTest(prefix=prefix):
                rows = parse_pasted_errors(header+'71\t2\tName\tInvalid\n'+prefix+'SKU\tInvalid SKU')
                self.assertEqual(rows[-1],('71','2','SKU','Invalid SKU'))

    def test_missing_and_excess_continuations_fail_closed(self):
        header = '\t'.join(HEADERS) + '\n'
        for tail in ('', '\n73\t1\tSKU\tInvalid', '\n71\t3\tSKU\tInvalid'):
            with self.subTest(tail=tail), self.assertRaisesRegex(ValueError,'Excel row 71'):
                parse_pasted_errors(header+'71\t2\tBrand\tInvalid'+tail)
        with self.assertRaises(ValueError):
            parse_pasted_errors(header+'71\t1\tBrand\tInvalid\nSKU\tInvalid')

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
            self.assertEqual(issues['C6'].value, 'Unsupported symbols\nInvalid')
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
            self.assertEqual(saved['MyGS1 Issue']['Q6'].value, 'Invalid')
            self.assertEqual(saved.sheetnames, ['MyGS1 Issue'])
            self.assertEqual(saved['MyGS1 Issue'].max_column, 17)
            saved.close()

    def test_missing_row_matches_only_unique_gtin(self):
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
            self.assertIn('06221381033812', saved['MyGS1 Issue']['C6'].value)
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
            self.assertEqual(saved['MyGS1 Issue']['O6'].value, 'Invalid')
            saved.close()

    def test_pasted_table_validation_and_reordered_headers(self):
        entries = parse_pasted_errors('Error Type\tColumn Name\tRow number\tError Count\t1 Invalid Lines\n'
                                      'Invalid\tProduct name\t6\t1\n')
        self.assertEqual(entries, [('6', '1', 'Product name', 'Invalid')])
        for invalid in ('', '6\t1\tName\tInvalid',
                        '\t'.join(HEADERS) + '\n1\tProduct SKU Number\tAlready exists ABC',
                        '\t'.join(HEADERS) + '\n\t1\tBarcode\tNo identifier supplied',
                        '\t'.join(HEADERS) + '\n0\t1\tName\tInvalid'):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                parse_pasted_errors(invalid)
        entries = parse_pasted_errors('\t'.join(HEADERS) + '\n6\t1\tName\t"Line one\nLine two"')
        self.assertEqual(entries[0][3], 'Line one\nLine two')

    def test_pasted_errors_export_separate_files_with_template(self):
        with TemporaryDirectory() as root:
            ready, errors, clean = (root / name for name in ('ready.xlsx', 'errors.xlsx', 'clean.xlsx'))
            book = Workbook()
            sheet = book.active
            sheet.title = 'Barcodes'
            sheet.cell(1, 1, 'Enter Data Below:')
            sheet.cell(1, 2, 'Barcode')
            sheet.cell(1, 16, 'Product Status')
            sheet.column_dimensions['B'].width = 25
            for row, barcode in ((6, '00123456'), (7, '00123457'), (9, '00123459')):
                sheet.cell(row, 2, barcode).number_format = '@'
            from openpyxl.styles import Font
            sheet.cell(9, 2).font = Font(bold=True)
            book.create_sheet('Lookup').append(['Do not export'])
            book.save(ready)
            book.close()
            digest = hashlib.sha256(ready.read_bytes()).digest()
            entries = parse_pasted_errors('\t'.join(HEADERS) + '\n9\t2\tName\tInvalid\n9\t2\tBrand\tDuplicate')
            with self.assertRaises(OSError):
                create_review(ready, None, errors, entries=entries,
                              clean_output_path=root / 'missing-folder' / 'clean.xlsx', strict_rows=True)
            self.assertFalse(errors.exists())
            result = create_review(ready, None, errors, entries=entries, clean_output_path=clean, strict_rows=True)
            self.assertEqual((result.matched, result.ready, result.errors), (1, 2, 2))
            self.assertEqual(result.clean_path, clean)
            for path, title in ((errors, 'MyGS1 Issue'), (clean, 'Clean')):
                saved = load_workbook(path)
                self.assertEqual(saved.sheetnames, [title])
                self.assertEqual(saved.active['P1'].value, 'Product Status')
                self.assertEqual(saved.active.column_dimensions['B'].width, 25)
                self.assertEqual(saved.active['B6'].number_format, '@')
                if path == errors:
                    self.assertEqual(saved.active['B6'].value, '00123459')
                    self.assertTrue(saved.active['B6'].font.bold)
                    self.assertEqual(saved.active['Q6'].value, 'Invalid\nDuplicate')
                else:
                    self.assertEqual(saved.active['B6'].value, '00123456')
                    self.assertEqual(saved.active['B7'].value, '00123457')
                    self.assertEqual(saved.active.max_column, 16)
                saved.close()
            self.assertEqual(hashlib.sha256(ready.read_bytes()).digest(), digest)
            before = errors.read_bytes()
            with self.assertRaisesRegex(ValueError, 'already exists'):
                create_review(ready, None, errors, entries=entries, clean_output_path=clean, strict_rows=True)
            self.assertEqual(errors.read_bytes(), before)

    def test_strict_rows_no_fallback_no_partial_files_and_no_empty_clean(self):
        with TemporaryDirectory() as root:
            ready, errors, clean = (root / name for name in ('ready.xlsx', 'errors.xlsx', 'clean.xlsx'))
            book = Workbook()
            book.active.title = 'GI_template'
            book.active.append(['gtin', 'name'])
            book.active.append(['00123456', 'Product'])
            book.save(ready)
            book.close()
            for row in (1, 3):
                with self.subTest(row=row), self.assertRaisesRegex(ValueError, 'No files created'):
                    create_review(ready, None, errors, entries=[(row, 1, 'Barcode', 'Already exists 00123456')],
                                  clean_output_path=clean, strict_rows=True)
                self.assertFalse(errors.exists())
                self.assertFalse(clean.exists())
            result = create_review(ready, None, errors, entries=[(2, 1, 'Name', 'Invalid')],
                                   clean_output_path=clean, strict_rows=True)
            self.assertIsNone(result.clean_path)
            self.assertFalse(clean.exists())
            self.assertTrue(errors.exists())

    def test_missing_row_sku_paste_and_unique_match(self):
        header = '\t'.join(HEADERS) + '\t1 Invalid Lines\n'
        message = 'Product SKU already exists in database 0619NPRM-XF'
        short = '1\tProduct SKU Number\t' + message
        explicit = '\t1\tProduct SKU Number\t' + message
        self.assertEqual(parse_pasted_errors(header + short), parse_pasted_errors(header + explicit))
        self.assertEqual(parse_pasted_errors(header + short + '\t1 Invalid Lines'),
                         parse_pasted_errors(header + explicit))
        self.assertEqual(parse_pasted_errors(header + short)[0][:2], ('', '1'))
        self.assertEqual(parse_pasted_errors(header + short.replace('1\t', '6\t', 1))[0][:2], ('', '6'))
        entries = parse_pasted_errors(header + short + '\n6\t1\tProduct english brand name\tDuplicated brand')
        self.assertEqual(entries[0], ('', '1', 'Product SKU Number', message))
        with TemporaryDirectory() as root:
            ready, errors, clean = (root / name for name in ('ready.xlsx', 'errors.xlsx', 'clean.xlsx'))
            book = Workbook()
            sheet = book.active
            sheet.title = 'Barcodes'
            sheet.cell(1, 2, 'Barcode')
            sheet.cell(1, 14, 'Sku Number')
            sheet.cell(1, 4, 'Brand Name English')
            sheet.cell(6, 2, '00123456')
            sheet.cell(6, 14, '0619NPRM-XF')
            sheet.cell(7, 2, '00123457')
            sheet.cell(7, 14, 'OTHER-SKU')
            book.save(ready)
            book.close()
            result = create_review(ready, None, errors, entries=entries, clean_output_path=clean, strict_rows=True)
            self.assertEqual((result.matched, result.ready, result.errors), (1, 1, 2))
            saved = load_workbook(errors)
            self.assertIn(message, saved.active['O6'].value)
            for coordinate in ('N6', 'D6', 'O6'):
                self.assertEqual(saved.active[coordinate].fill.fgColor.rgb, 'FFFFFF00')
                self.assertEqual(saved.active[coordinate].fill.patternType, 'solid')
            self.assertNotEqual(saved.active['B6'].fill.fgColor.rgb, 'FFFFFF00')
            self.assertIn('Duplicated brand', saved.active['O6'].value)
            self.assertEqual(saved.active['N6'].value, '0619NPRM-XF')
            saved.close()
            saved = load_workbook(clean)
            self.assertEqual(saved.active['N6'].value, 'OTHER-SKU')
            self.assertNotEqual(saved.active['N6'].fill.fgColor.rgb, 'FFFFFF00')
            self.assertNotEqual(saved.active['D6'].fill.fgColor.rgb, 'FFFFFF00')
            saved.close()
            errors.unlink()
            clean.unlink()
            for sku in ('0619NPRM-XF-extra', '0619nprm-xf'):
                with self.subTest(sku=sku), self.assertRaisesRegex(ValueError, 'No files created'):
                    create_review(ready, None, errors, entries=[('', '1', 'Product SKU Number',
                                  'Product SKU already exists in database ' + sku)], strict_rows=True)
                self.assertFalse(errors.exists())
            book = load_workbook(ready)
            book.active['N7'] = '0619NPRM-XF'
            book.save(ready)
            book.close()
            with self.assertRaisesRegex(ValueError, 'No files created'):
                create_review(ready, None, errors, entries=entries, clean_output_path=clean, strict_rows=True)
            self.assertFalse(errors.exists())
            self.assertFalse(clean.exists())

    def test_grouped_gtins_and_extra_category_layout(self):
        header = '\t'.join(HEADERS) + '\t4 Invalid Lines\n'
        pasted = (header + '2\tProduct Barcode\tProduct barcode is not belongs account 6223020730014\n'
                  'Product Barcode\tProduct barcode already exists in database 6222006504328, 6222006504311, 6222006504342')
        entries = parse_pasted_errors(pasted)
        self.assertEqual(entries[0][:3], ('', '2', 'Product Barcode'))
        self.assertEqual(entries[1][:3], ('', '', 'Product Barcode'))
        categorized = parse_pasted_errors(header + '6\t1\tBelongs to another account\tProduct Barcode\tProduct barcode is not belongs account 6223020730014')
        self.assertEqual(categorized[0][0], '6')
        self.assertEqual(categorized[0][2], 'Product Barcode')
        self.assertIn('Belongs to another account:', categorized[0][3])
        with TemporaryDirectory() as root:
            ready, errors, clean = (root / name for name in ('ready.xlsx', 'errors.xlsx', 'clean.xlsx'))
            book = Workbook()
            book.active.title = 'Barcodes'
            book.active.cell(1, 2, 'Barcode')
            ids = ['6223020730014', '6222006504328', '6222006504311', '6222006504342', '00123456']
            for row, gtin in enumerate(ids, 6):
                book.active.cell(row, 2, gtin)
            book.save(ready)
            book.close()
            result = create_review(ready, None, errors, entries=entries, clean_output_path=clean, strict_rows=True)
            self.assertEqual((result.matched, result.ready, result.errors), (4, 1, 2))
            saved = load_workbook(errors)
            for row, gtin in enumerate(ids[:4], 6):
                self.assertEqual(saved.active.cell(row, 2).value, gtin)
                self.assertEqual(saved.active.cell(row, 2).fill.fgColor.rgb, 'FFFFFF00')
                if row == 6:
                    self.assertIn('Product barcode', saved.active.cell(row, 3).value)
                else:
                    self.assertEqual(saved.active.cell(row, 3).value, 'Barcode already exists')
            saved.close()
            saved = load_workbook(clean)
            self.assertEqual(saved.active['B6'].value, '00123456')
            saved.close()
            errors.unlink()
            clean.unlink()
            for message in ('Barcode already exists 00123456, 00999999',):
                with self.assertRaisesRegex(ValueError, 'GTIN 00999999'):
                    create_review(ready, None, errors, entries=[('', 1, 'Product Barcode', message)], strict_rows=True)
                self.assertFalse(errors.exists())
            result = create_review(ready, None, errors, entries=[('', 1, 'Product Barcode', 'Barcode already exists 00123456')], strict_rows=True)
            self.assertEqual(result.matched, 1)
            errors.unlink()
            book = load_workbook(ready)
            book.active.cell(11, 2, '00123456')
            book.save(ready)
            book.close()
            with self.assertRaisesRegex(ValueError, 'GTIN 00123456'):
                create_review(ready, None, errors, entries=[('', 1, 'Product Barcode', 'Barcode already exists 00123456')], strict_rows=True)
            self.assertFalse(errors.exists())

    def test_error_type_filename_count_and_worksheet(self):
        with TemporaryDirectory() as root:
            ready = root / 'Long_original_ready_name.xlsx'
            book = Workbook()
            book.active.title = 'GI_template'
            book.active.append(['gtin'])
            ids = ['6222006504328', '6222006504311', '6222006504342', '6223020730014']
            for gtin in ids:
                book.active.append([gtin])
            book.save(ready)
            book.close()
            message = 'Product barcode already exists in database ' + ', '.join(ids)
            result = create_review(ready, None, root / 'placeholder.xlsx',
                                   entries=[('', 1, 'Product Barcode', message)], strict_rows=True, name_by_error=True)
            self.assertEqual(result.path.name, 'Barcode Already Exists_4.xlsx')
            saved = load_workbook(result.path)
            self.assertEqual(saved.sheetnames, ['Barcode Already Exists'])
            self.assertEqual(saved.active['B2'].value, 'Barcode Already Exists')
            self.assertEqual(saved.active['B2'].comment.text, message)
            self.assertNotIn('Column Name:', saved.active['B2'].value)
            saved.close()
            with self.assertRaisesRegex(ValueError, 'already exists'):
                create_review(ready, None, root / 'placeholder.xlsx',
                              entries=[('', 1, 'Product Barcode', message)], strict_rows=True, name_by_error=True)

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
