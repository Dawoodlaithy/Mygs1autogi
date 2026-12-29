from dataclasses import replace
import unittest
from openpyxl import load_workbook
from converter.routing import convert_file
from converter.pharma_conversion import validation_errors
import test_combined_batch as batch_fixtures
from test_mygs1_review import TemporaryDirectory


class RequiredVariantTests(unittest.TestCase):
    def test_md_gi_missing_function_and_combined_missing_fields(self):
        with TemporaryDirectory() as root:
            files, options = batch_fixtures.CombinedBatchTests().fixtures(root)
            book = load_workbook(files[0])
            book.active['F2'] = '   '
            for field in ('D3', 'F3', 'H3'):
                book.active[field] = None
            book.save(files[0])
            book.close()
            result = convert_file(files[0], replace(options, mode='md', exception=True))
            self.assertEqual(result.ready_counts['GI'], 0)
            self.assertIn('Empty Cells', result.row_issues[2])
            self.assertIn('Empty Cells', result.row_issues[3])
            self.assertIn('Variant English is Needed', result.row_issues[3])
            report = load_workbook(result.issue_files['Empty Cells_GI'])
            messages = [str(row[5]) for row in report['Routing Diagnostics'].values]
            self.assertTrue(any('Missing Functional Name English' in m for m in messages))
            self.assertTrue(any('Missing Brand Name English, Functional Name English' in m for m in messages))
            report.close()

    def test_md_gi_requires_english_brand_and_preserves_variant(self):
        for mode in ('md', 'gsync'):
            with self.subTest(mode=mode), TemporaryDirectory() as root:
                files, options = batch_fixtures.CombinedBatchTests().fixtures(root)
                book = load_workbook(files[0])
                book.active['D2'] = '   '
                book.active['H3'] = 'Device M365'
                book.save(files[0])
                book.close()
                result = convert_file(files[0], replace(options, mode=mode))
                self.assertEqual(result.ready_counts['GI'], 1 if mode == 'md' else 2)
                if mode == 'md':
                    self.assertIn('Empty Cells', result.row_issues[2])
                    self.assertIn('Empty Cells_GI', result.issue_files)
                    ready = load_workbook(result.outputs['GI'])
                    self.assertEqual(ready['GI_template']['D2'].value, 'Device M365')
                    ready.close()

    def test_only_medical_requires_variant(self):
        for mode, general, importing in (('md', False, None), ('md', True, None), ('pharma', False, None),
                                         ('import', False, 'md'), ('general', False, None),
                                         ('gsync', False, None), ('import', False, 'general')):
            with self.subTest(mode=mode, general=general, importing=importing), TemporaryDirectory() as root:
                files, options = batch_fixtures.CombinedBatchTests().fixtures(root, pharma=mode == 'pharma')
                book = load_workbook(files[0])
                book.active['H2'] = '   '
                book.save(files[0])
                book.close()
                result = convert_file(files[0], replace(options, mode=mode, general=general, import_type=importing))
                required = mode == 'md' or importing == 'md'
                self.assertEqual('Variant English is Needed' in result.row_issues[2], required)
                self.assertEqual(result.ready_counts['GI'], 1 if required else 2)
                if required:
                    self.assertIn('Variant English is Needed_GI', result.issue_files)
                self.assertNotIn('Variant English is Needed', result.row_issues[3])

    def test_pharma_allows_blank_variant_and_md_exception_cannot_bypass_it(self):
        row = [None] * 22
        self.assertNotIn('Variant English is Needed', validation_errors(row))
        row[7] = 'Model A'
        self.assertNotIn('Variant English is Needed', validation_errors(row))
        for mode in ('md', 'pharma'):
            with self.subTest(mode=mode), TemporaryDirectory() as root:
                files, options = batch_fixtures.CombinedBatchTests().fixtures(root, pharma=mode == 'pharma')
                book = load_workbook(files[0])
                book.active['H2'] = None
                book.save(files[0])
                book.close()
                result = convert_file(files[0], replace(options, mode=mode, exception=True))
                self.assertEqual('Variant English is Needed' in result.row_issues[2], mode == 'md')
                self.assertEqual(result.ready_counts['GI'], 1 if mode == 'md' else 2)
