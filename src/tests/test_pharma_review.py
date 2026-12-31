from pathlib import Path
import unittest

from openpyxl import Workbook, load_workbook

from converter.modes.pharma import HEADERS, UNDER_HEADERS, consistency_reviews
from converter.paths import organize_result
from converter.routing import convert_file, run_files
from converter.runner import RunOptions
from test_flexible_start_rows import folder


def product(gtin, name):
    return [None, gtin, 'GTIN', name, 'اسم ' + name[-1], 'Drug', 'دواء', 'Cream', 'كريم',
            1, 'Base box', 'Egypt', 'Pharmaceutical Drugs', None, None, None,
            '123/2019', '21-08-2019', 'Human Pharmaceutical', 'Topical Cream', 'Box', None]


def save(path, headers, *rows):
    book = Workbook()
    book.active.append(headers)
    for row in rows:
        book.active.append(row)
    book.save(path)
    book.close()
    return path


def options(root, callback):
    return RunOptions(Path(__file__).resolve().parents[2], root / 'out', root / 'unused.xlsx',
                      ticket_id='review', mode='pharma', pharma_reviewer=callback)


class PharmaReviewTests(unittest.TestCase):
    def test_consistency_checks_independently(self):
        row = product('6221151005155', 'Sample 1')
        row[5] = 'ديكلوفين بلس'
        self.assertIn('Functional Name English', consistency_reviews({2: row})[2][0])
        row[5] = 'Drug'
        row[19:21] = ['Film Coated Tablets', '10 capsules']
        self.assertIn('Pack Info English', consistency_reviews({2: row})[2][0])
        row[20] = '10 tablets'
        self.assertFalse(consistency_reviews({2: row, 3: row.copy()}))
        other = row.copy()
        other[3] = 'Another name'
        self.assertEqual(set(consistency_reviews({2: row, 3: other})), {2, 3})

    def test_pharco_consistency_before_export(self):
        with folder() as root:
            rows = []
            for gtin, name, arabic, variant, form in (
                ('6221151554783', 'Benfocobal', 'بنفوكوبال', 'Tablets', 'Film Coated Tablets'),
                ('6221151015611', 'Hostapred', 'هوستابريد', '100 ml oral solution', 'Oral Solution'),
                ('6221151015628', 'Hostapred Forte', 'هوستابريد فورت', '100 ml oral solution', 'Oral Solution'),
                ('6223000013144', 'Etodine', 'ايتودين', '300 mg Tablets', 'Soft Gelatin Capsule'),
                ('6221151005155', 'Declophen Plus', 'ايتودين', '20 Capsules', 'Hard Gelatin Capsules'),
            ):
                row = product(gtin, name)
                row[4], row[7], row[8], row[16], row[19] = arabic, variant, None, gtin[-5:], form
                rows.append(row)
            rows[3][8] = '300 مجم اقراص'
            rows[3][20] = '10 soft gelatin capsules'
            rows[4][5] = 'ديكلوفين بلس'
            source = save(root/'trial.xlsx', HEADERS, *rows)
            result = convert_file(source, options(root, None))
            self.assertEqual(result.ready_counts['MyGS1'], 3, result.row_issues)
            for key, expected in (('MyGS1', rows[:3]), ('Pharma Consistency Review_MyGS1', rows[3:])):
                path = (result.outputs if key == 'MyGS1' else result.issue_files)[key]
                book = load_workbook(path, read_only=True)
                try:
                    data = [r for r in book['Barcodes'].iter_rows(min_row=6, values_only=True) if r[1]]
                    self.assertEqual([r[1] for r in data], [r[1] for r in expected])
                    if key != 'MyGS1':
                        self.assertIn('Dosage Form', data[0][-1])
                        self.assertIn('Functional Name English', data[1][-1])
                        self.assertTrue(all('multiple English names' in r[-1] for r in data))
                finally:
                    book.close()

    def test_type_then_dosage_and_partial_approval(self):
        with folder() as root:
            first = product('6221075034286', 'Sample 1')
            second = product('6221075032633', 'Sample 2')
            for row in (first, second):
                row[18:20] = ['Human Pharmaceutica', 'Topical cream']
            source = save(root/'trial.xlsx', HEADERS, first, second)
            original = source.read_bytes()
            stages = []

            def decide(path, registration, items):
                self.assertEqual(registration, 'Registered')
                stages.append(items[0].field)
                if items[0].field == 18:
                    return {i.key:'Human Pharmaceutical' for i in items}
                self.assertEqual(items[0].category, 'Human Pharmaceutical')
                self.assertEqual(items[0].group,items[1].group)
                self.assertEqual(items[0].ranked[0], ('Topical Cream',100))
                return {items[0].key:'Topical Cream'}

            result = convert_file(source,options(root,decide))
            self.assertEqual(stages,[18,19])
            self.assertEqual(result.ready_counts['MyGS1'],1)
            self.assertIn('Invalid Data',result.row_issues[3])
            self.assertEqual(source.read_bytes(),original)
            book = load_workbook(result.outputs['MyGS1'],read_only=True)
            self.assertEqual(book['Barcodes']['T6'].value,'Topical Cream')
            book.close()
            audit = load_workbook(result.matching_audit,read_only=True)
            self.assertEqual(audit.active.max_row,5)
            audit.close()

    def test_mixed_batch_and_reordered_under_registration(self):
        with folder() as root:
            a = product('6221075034286','Sample 1')
            b = product('6221075032633','Sample 2')
            b[19] = 'Topical cream'
            order = [*range(16),19,18,20,21]
            files = [save(root/'registered.xlsx',HEADERS,a),
                     save(root/'under.xlsx',[HEADERS[i] for i in order],[b[i] for i in order])]
            events = []
            def decide(path, registration, items):
                self.assertEqual(registration,'Under Registration')
                return {i.key:'Topical Cream' for i in items}
            config = options(root,decide)
            self.assertEqual(run_files(files,config,events.append),0)
            result = next(e['result'] for e in events if e['kind']=='result')
            self.assertEqual(result.ready_counts['MyGS1'],2)
            organize_result(result,config.output_dir)
            self.assertTrue(result.matching_audit.is_file())
            for key,headers in [('MyGS1',HEADERS),('MyGS1 Under Registration',UNDER_HEADERS)]:
                book = load_workbook(result.outputs[key],read_only=True)
                self.assertEqual(next(book['Barcodes'].values),headers)
                self.assertEqual(book['Barcodes'].cell(6,headers.index('Dosage Form')+1).value,'Topical Cream')
                book.close()

    def test_unapproved_fuzzy_fields_are_held_and_manual_values_revalidated(self):
        with folder() as root:
            row = product('6221075034286','Sample 1')
            row[10:13] = ['Base boox','Egypt, Saudii Arabia','Pharmaceutical Drugss']
            path = save(root/'review.xlsx',HEADERS,row)
            result = convert_file(path, options(root,None))
            self.assertEqual(result.ready_counts['MyGS1'],0)
            self.assertIn('Mapping Review',result.row_issues[2])

            def approve(path, registration, items):
                self.assertEqual({i.field for i in items},{10,11,12})
                replacements = {10:'Base box',11:'Saudi Arabia',12:'Pharmaceutical Drugs'}
                return {i.key:replacements[i.field] for i in items}
            result = convert_file(path, options(root,approve))
            self.assertEqual(result.ready_counts['MyGS1'],1)
            book = load_workbook(result.outputs['MyGS1'],read_only=True)
            self.assertEqual(book.active['L6'].value,'Egypt,Saudi Arabia')
            book.close()

    def test_incomplete_headers_require_confirmation(self):
        with folder() as root:
            file = save(root/'partial.xlsx',HEADERS[:17]+HEADERS[18:],
                        product('6221075034286','Sample 1')[:17]+product('6221075034286','Sample 1')[18:])
            with self.assertRaisesRegex(ValueError,'Confirm Pharma'):
                convert_file(file,options(root,None))
