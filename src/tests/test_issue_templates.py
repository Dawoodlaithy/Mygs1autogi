"""Exercise the real routing entry point and reopen its Excel feedback files."""
import hashlib
from pathlib import Path
import sys
from contextlib import contextmanager
import shutil
import uuid
import unittest
from datetime import datetime, date
from io import BytesIO

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from converter.config import SOURCE_HEADERS
from converter.language import correct, english_fields
from converter.modes import pharma
from converter.modes.general import template_book
from converter.routing import convert_file
from converter.runner import RunOptions
from converter.text import clean_descriptions

ROOT = Path(__file__).resolve().parents[2]


@contextmanager
def test_folder():
    # Normal inherited Windows ACLs (Python 3.14's private temp-directory ACL
    # prevents the managed execution account from reopening its own files).
    folder = ROOT / 'src' / 'tests' / ('run-' + uuid.uuid4().hex)
    folder.mkdir()
    try:
        yield folder
    finally:
        assert folder.resolve().parent == (ROOT / 'src' / 'tests').resolve()
        shutil.rmtree(folder)


class IssueTemplates(unittest.TestCase):
    def test_pharma_registration_date_display(self):
        book = Workbook()
        values = [datetime(2026, 11, 5), date(2026, 1, 2), '03/04/2026', None, 'invalid']
        for row, value in enumerate(values, 1):
            cell = book.active.cell(row, 1, value)
            pharma.format_registration_date(cell)
        buffer = BytesIO()
        book.save(buffer)
        book.close()
        buffer.seek(0)
        saved = load_workbook(buffer)
        self.assertEqual(saved.active['A1'].value, datetime(2026, 11, 5))
        self.assertEqual(saved.active['A3'].value, datetime(2026, 4, 3))
        self.assertIsNone(saved.active['A4'].value)
        self.assertEqual(saved.active['A5'].value, 'invalid')
        for row in range(1, 6):
            self.assertEqual(saved.active.cell(row, 1).number_format, 'dd/mm/yyyy')
        saved.close()

    def test_text_rules(self):
        for family in ('general', 'md', 'pharma'):
            values = [None] * 16
            values[3] = '  first   sentence. second API  '
            values[4] = '  منتج   10x20 × 30  '
            values[5] = values[7] = '  mixed   CASE  '
            values[6] = values[8] = '  وصف  '
            result = clean_descriptions(values, family)
            self.assertEqual(result[3], 'First sentence. Second API' if family == 'general' else 'first sentence. second API')
            self.assertEqual(result[4], 'منتج 10*20 * 30')
            corrected, review = correct(result)
            self.assertFalse(review)
            self.assertEqual(english_fields(corrected, SOURCE_HEADERS), [])

    def test_returned_files_keep_family_template(self):
        cases = [('general', 'Upload Mygs1.xlsx'), ('md', 'MD General Sheet.xlsx'),
                 ('pharma', 'Products-with-Barcode-Pharma.xlsx')]
        with test_folder() as folder:
            folder = Path(folder)
            for family, filename in cases:
                with self.subTest(family=family):
                    template = ROOT / 'src' / 'Reference' / filename
                    reference = template_book(template)
                    metadata = [[c.value for c in row] for row in reference['Barcodes'].iter_rows(min_row=1, max_row=5)]
                    validations = len(reference['Barcodes'].data_validations.dataValidation)
                    lookups = reference.sheetnames
                    reference.close()
                    source = folder / (family + '.xlsx')
                    book = Workbook()
                    sheet = book.active
                    sheet.title = 'Input'
                    sheet.append(list(pharma.HEADERS if family == 'pharma' else SOURCE_HEADERS))
                    # Both barcode destinations plus a blank barcode; deliberate missing
                    # mandatory fields guarantee feedback instead of ready uploads.
                    for gtin in ('6221234567890', '1234567890123', None):
                        values = [None] * (22 if family == 'pharma' else 16)
                        values[1] = gtin
                        values[3] = '  sample   API  '
                        values[4] = '  منتج   10x20 × 30  '
                        if family == 'pharma':
                            values[17] = '5-11-2026'
                            values[20] = '  Pack   API  '
                            values[21] = '  عبوة   2x3 × 4 PVDC '
                        sheet.append(values)
                    book.save(source)
                    book.close()
                    before = hashlib.sha256(source.read_bytes()).digest()
                    options = RunOptions(root=ROOT, output_dir=folder / 'output', gpc=folder / 'absent.xlsx',
                                         mode=family, upload_template=template,
                                         template=template if family == 'pharma' else None,
                                         ticket_id='feedback-test', data_start_row=2, sheet_name='Input')
                    result = convert_file(source, options)
                    self.assertEqual(result.rejected_count, 3)
                    self.assertTrue(result.issue_files)
                    returned_rows = set()
                    for path in result.issue_files.values():
                        saved = load_workbook(path)
                        self.assertEqual(saved.active.title, 'Barcodes')
                        self.assertTrue(set(lookups).issubset(saved.sheetnames))
                        sheet = saved['Barcodes']
                        for r, row in enumerate(metadata, 1):
                            self.assertEqual([sheet.cell(r,c).value for c in range(1,len(row)+1)], row)
                        self.assertEqual(len(sheet.data_validations.dataValidation), validations)
                        self.assertEqual(sheet.cell(1,sheet.max_column).value, 'Issues')
                        for r, row in enumerate(sheet.iter_rows(min_row=6, values_only=True), 6):
                            if not any(value is not None for value in row):
                                continue
                            self.assertEqual(row[3], 'Sample API' if family == 'general' else 'sample API')
                            self.assertEqual(row[4], 'منتج 10*20 * 30')
                            self.assertTrue(row[-1])
                            if family == 'pharma':
                                self.assertEqual(sheet.cell(r, 18).number_format, 'dd/mm/yyyy')
                                self.assertEqual(sheet.cell(r, 18).value, datetime(2026, 11, 5))
                                self.assertEqual(row[20], 'Pack API')
                                self.assertEqual(row[21], 'عبوة 2*3 * 4 بي في دي سي')
                        returned_rows.update(row[2] for row in saved['Routing Diagnostics'].iter_rows(min_row=2,values_only=True))
                        saved.close()
                    self.assertEqual(returned_rows, {2,3,4})
                    self.assertEqual(hashlib.sha256(source.read_bytes()).digest(), before)


if __name__ == '__main__':
    unittest.main()
