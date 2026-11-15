"""Language issue labels, overlapping classifications and real template exports."""
from datetime import date
import hashlib
from pathlib import Path
import shutil
import uuid

from openpyxl import load_workbook
import pytest

from converter.config import SOURCE_HEADERS, GI_COLUMNS
from converter.language import english_issues
from converter.modes.general import template_book
from converter.routing import convert_file
from converter.runner import RunOptions


ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def folder():
    path = ROOT / '.cache' / ('language-tests-' + uuid.uuid4().hex)
    path.mkdir(parents=True)
    yield path
    shutil.rmtree(path)


def test_field_labels_and_full_details():
    values = [None] * 16
    values[4], values[6], values[8] = 'جهاز PCR', 'منتج USB', 'موديل ABC'
    findings = english_issues(values, SOURCE_HEADERS)
    assert set(findings) == {'Eng Charc in Brnd Arab', 'Eng Charc in Func Arab', 'Eng Charc in Vrnt Arab'}
    assert findings['Eng Charc in Brnd Arab'] == 'English letters in Brand Name Arabic: PCR'
    assert english_issues(['عبوة PACK'], ['Pack Info Arabic']) == {
        'Eng Charc in Pack Arab': 'English letters in Pack Info Arabic: PACK'}
    assert all(len(name) <= 31 for name in findings)


def test_generated_field_labels_and_composed_name_exclusion():
    values = [None] * len(GI_COLUMNS)
    values[2], values[4], values[6], values[8], values[12] = ['جهاز PCR'] * 5
    findings = english_issues(values, GI_COLUMNS, ignore=('arabic_name',))
    assert set(findings) == {'Eng Charc in Brnd Arab', 'Eng Charc in Func Arab',
                             'Eng Charc in Vrnt Arab', 'Eng Charc in NetCnt Arab'}


def source_file(folder, *, english_brand_problem=False):
    book = template_book(ROOT / 'Reference/Upload Mygs1.xlsx')
    sheet = book['Barcodes']
    for row in sheet.iter_rows(min_row=6):
        for cell in row:
            cell.value = None
    gtins = ('6225000864726', '6225000864719', None, '8720689016490')
    for row, gtin in enumerate(gtins, 6):
        values = [None, gtin, 'GTIN', 'PCR system', 'جهاز PCR', 'Device', 'جهاز PCR',
                  f'Model {row}', f'موديل {row}', 1, 'Piece', 'Egypt', 'Medical Devices', None, None, None]
        if english_brand_problem:
            values[3], values[4], values[6] = 'System جهاز', 'جهاز', 'جهاز'
        for col, value in enumerate(values, 1):
            sheet.cell(row, col, value)
    path = folder / '35820.xlsx'
    book.save(path)
    book.close()
    return path


def test_exports_are_field_specific_without_generic_duplicates(folder):
    path = source_file(folder)
    before = hashlib.sha256(path.read_bytes()).digest()
    result = convert_file(path, RunOptions(ROOT.parent, folder / 'output',
        ROOT / 'Reference/GPC as of May 2026 v20260520 GB.xlsx', mode='general',
        ticket_id='115150', processing_date=date(2026, 11, 15)))
    expected = {'Eng Charc in Brnd Arab', 'Eng Charc in Func Arab'}
    assert result.input_count == result.rejected_count == 4
    assert len(result.issue_files) == 6  # Each field in MyGS1, GI and Import.
    assert set(result.category_counts) == expected
    for row_issues in result.row_issues.values():
        assert set(row_issues) == expected
    for issue, exported in result.issue_files.items():
        assert issue.startswith(tuple(expected))
        assert 'Brand Language Review' not in exported.name
        assert 'English Character in Arabic Data' not in exported.name
        book = load_workbook(exported, read_only=True, data_only=True)
        try:
            assert 'Brand Name Arabic: PCR' in book['Barcodes']['Q6'].value
            assert 'Functional Name Arabic: PCR' in book['Barcodes']['Q6'].value
        finally:
            book.close()
    assert hashlib.sha256(path.read_bytes()).digest() == before


def test_independent_english_brand_problem_still_requires_review(folder):
    path = source_file(folder, english_brand_problem=True)
    result = convert_file(path, RunOptions(ROOT.parent, folder / 'output',
        ROOT / 'Reference/GPC as of May 2026 v20260520 GB.xlsx', mode='general', ticket_id='115150'))
    assert all('Brand Language Review' in labels for labels in result.row_issues.values())
    assert not any('Eng Charc in Brnd Arab' in labels for labels in result.row_issues.values())
