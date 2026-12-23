"""GTK classifications and MyGS1 exports, including source preservation."""
import hashlib
from pathlib import Path
import shutil
import uuid

from openpyxl import Workbook, load_workbook
import pytest

from converter.config import SOURCE_HEADERS, GI_COLUMNS
from converter.gtk_review import collect_errors, create_gtk_review, create_gtk_issue_files, issue_sheet_name
from converter.modes.general import template_book


ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / 'Reference' / 'Upload Mygs1.xlsx'


@pytest.fixture
def folder():
    path = ROOT / '.cache' / ('gtk-tests-' + uuid.uuid4().hex)
    path.mkdir(parents=True)
    yield path
    shutil.rmtree(path)


def gtk_file(folder):
    book = Workbook()
    sheet = book.active
    sheet.title = 'gtk_check_digit'
    sheet.append(['original_gtin', 'status', 'resolved_number'])
    for gtin in ('1234567890123', '2234567890123', '3234567890123', '4234567890123'):
        sheet.append([gtin, 'invalid check digit' if gtin.startswith('1') else 'check digit is correct', gtin])
    sheet = book.create_sheet('gtk_grp_licences')
    sheet.append(['requested_gtin', 'licenceKey', 'licenceStatus'])
    sheet.append(['01234567890123', '123456', 'INACTIVE'])
    sheet.append(['2234567890123', '223456', 'ACTIVE'])
    sheet.append(['3234567890123', None, None])
    # Fourth requested GTIN has no licence row at all.
    sheet = book.create_sheet('gtk_gi_errors')
    sheet.append(['requested_gtin', 'errors'])
    sheet.append(['1234567890123', 'Product is inactive'])
    sheet.append(['2234567890123', 'Product is unassigned'])
    sheet.append(['3234567890123', "[{'errorCode':'E039','message':'Unsupported number'}]"])
    sheet.append(['4234567890123', 'Product is unassigned'])
    sheet = book.create_sheet('gtk_grp')
    sheet.append(['requested_gtin', 'gtinRecordStatus', 'validationErrors'])
    sheet.append(['01234567890123', 'INACTIVE', '[{"errors":[{"errorCode":"E002","message":"Incorrect check digit"}]}]'])
    sheet.append(['2234567890123', 'OK', None])
    sheet.append(['3234567890123', None, None])
    sheet.append(['4234567890123', None, "[{'errors':[{'errorCode':'E100','message':'Other validation failure'}]}]"])
    path = folder / 'gtk.xlsx'
    book.save(path)
    book.close()
    return path


def original_file(folder, *, duplicate=False, missing=False):
    book = Workbook()
    sheet = book.active
    sheet.title = 'Original Sheet'
    sheet.append(SOURCE_HEADERS)
    gtins = ['1234567890123', '2234567890123', '3234567890123', '4234567890123']
    if duplicate:
        gtins.append(gtins[0])
    if missing:
        gtins.remove('3234567890123')
    for gtin in gtins:
        values = [None] * 16
        values[1:6] = [gtin, 'GTIN', '=Original brand', 'Original Arabic brand', 'Original function']
        values[9:13] = [1, 'Piece', 'Egypt', 'Category']
        sheet.append(values)
        sheet.cell(sheet.max_row, 4).data_type = 's'
    path = folder / 'original.xlsx'
    book.save(path)
    book.close()
    return path


def test_classifications_merge_and_exclusions(folder):
    errors = collect_errors(gtk_file(folder))
    assert len(errors) == 3
    assert set(errors['01234567890123']) == {'Invalid check digit', 'Inactive'}
    assert '02234567890123' not in errors
    assert errors['03234567890123'] == ['No license']
    assert set(errors['04234567890123']) == {'Other validation failure', 'No license'}


def test_export_template_original_details_and_source_preservation(folder):
    gtk, original = gtk_file(folder), original_file(folder)
    before = {p: hashlib.sha256(p.read_bytes()).digest() for p in (gtk, original, TEMPLATE)}
    output = folder / 'review.xlsx'
    result = create_gtk_review(original, gtk, output, TEMPLATE)
    assert result.products == 3
    assert result.counts == {'Invalid check digit': 1, 'Inactive': 1, 'No license': 2, 'Other validation failure': 1}
    book = load_workbook(output)
    template = template_book(TEMPLATE)
    try:
        sheet = book['Invalid check digit (1)']
        assert sheet['B6'].value == '1234567890123'
        assert sheet['B6'].data_type == 's'
        assert sheet['D6'].value == '=Original brand'
        assert sheet['D6'].data_type == 's'
        assert sheet['F6'].value == 'Original function'
        assert sheet['Q6'].value == 'Invalid check digit; Inactive'
        assert sheet['B7'].value is None
        assert book['Inactive (1)']['B6'].value == sheet['B6'].value
        assert book['Inactive (1)']['Q6'].value == 'Invalid check digit; Inactive'
        assert book['No license (2)']['B6'].value == '3234567890123'
        assert book['No license (2)']['Q6'].value == 'No license'
        assert book['No license (2)']['B7'].value == '4234567890123'
        assert book['Other validation failure (1)']['B6'].value == '4234567890123'
        assert book['No license (2)']['Q7'].value == 'Other validation failure; No license'
        assert sheet['Q1'].value == 'Issues'
        assert sheet['B9'].value is None
        assert sheet['B2'].value == template['Barcodes']['B2'].value
        assert sheet['B1']._style == template['Barcodes']['B1']._style
        assert len(sheet.data_validations.dataValidation) == len(template['Barcodes'].data_validations.dataValidation)
        assert 'GTK Errors' not in book and 'Barcodes' not in book
        assert len(book.sheetnames) == len(template.sheetnames) + 3
        for label, count in result.counts.items():
            target = book[f'{label} ({count})']
            gtins = [target.cell(row, 2).value for row in range(6, target.max_row + 1)
                     if target.cell(row, 2).value is not None]
            assert len(gtins) == len(set(gtins)) == count
            assert len(target.data_validations.dataValidation) == len(template['Barcodes'].data_validations.dataValidation)
    finally:
        book.close()
        template.close()
    for path, digest in before.items():
        assert hashlib.sha256(path.read_bytes()).digest() == digest
    with pytest.raises(ValueError, match='already exists'):
        create_gtk_review(original, gtk, output, TEMPLATE)
    with pytest.raises(ValueError, match='source files'):
        create_gtk_review(original, gtk, original, TEMPLATE)


@pytest.mark.parametrize('duplicate,missing,reason', [(True, False, 'Multiple original'), (False, True, 'not found')])
def test_ambiguous_or_missing_source_does_not_publish(folder, duplicate, missing, reason):
    gtk = gtk_file(folder)
    original = original_file(folder, duplicate=duplicate, missing=missing)
    output = folder / 'review.xlsx'
    with pytest.raises(ValueError, match=reason):
        create_gtk_review(original, gtk, output, TEMPLATE)
    assert not output.exists()


def test_invalid_workbook_is_rejected(folder):
    original = original_file(folder)
    with pytest.raises(ValueError, match='missing worksheet'):
        collect_errors(original)


def test_unassigned_only_does_not_create_export(folder):
    gtk = gtk_file(folder)
    book = load_workbook(gtk)
    for name in book.sheetnames:
        sheet = book[name]
        sheet.delete_rows(2, sheet.max_row)
    book['gtk_check_digit'].append(['2234567890123', 'check digit is correct', '2234567890123'])
    book['gtk_grp_licences'].append(['2234567890123', '223456', 'ACTIVE'])
    book['gtk_gi_errors'].append(['2234567890123', 'Product is unassigned'])
    book['gtk_grp'].append(['2234567890123', 'OK', None])
    book.save(gtk)
    book.close()
    assert collect_errors(gtk) == {}
    output = folder / 'review.xlsx'
    with pytest.raises(ValueError, match='No qualifying GTK errors'):
        create_gtk_review(original_file(folder), gtk, output, TEMPLATE)
    assert not output.exists()


def test_issue_sheet_names_keep_counts_and_resolve_collisions():
    label = 'Very long invalid / issue: name? ' * 3
    first = issue_sheet_name(label, 123, [])
    second = issue_sheet_name(label, 123, [first.upper()])
    assert first != second
    for name in (first, second):
        assert len(name) <= 31
        assert name.endswith(' (123)')
        assert not any(char in name for char in '\\/*?:[]')


def test_ready_workbook_reports_which_input_is_required(folder):
    gtk = gtk_file(folder)
    ready = folder / 'GI_Ready.xlsx'
    book = Workbook()
    sheet = book.active
    sheet.title = 'GI_template'
    sheet.append(GI_COLUMNS)
    sheet.append(['1234567890123'] + [None] * 23)
    book.save(ready)
    book.close()
    output = folder / 'review.xlsx'
    with pytest.raises(ValueError, match='In the second file picker, select the original input workbook'):
        create_gtk_review(ready, gtk, output, TEMPLATE)
    assert not output.exists()
    with pytest.raises(ValueError, match='must be different files'):
        create_gtk_review(gtk, gtk, output, TEMPLATE)


def test_separate_issue_workbooks_and_existing_file_protection(folder):
    gtk, original = gtk_file(folder), original_file(folder)
    output = folder / 'separate'
    result = create_gtk_issue_files(original, gtk, output, TEMPLATE, ticket_id='00115174')
    assert result.products == 3
    assert len(result.files) == 4
    template = template_book(TEMPLATE)
    try:
        for issue, count in result.counts.items():
            path = result.files[issue]
            assert path.name == f"{issue.replace(' ', '_')}_MyGS1_{count}_00115174.xlsx"
            book = load_workbook(path)
            try:
                assert set(book.sheetnames) == (set(template.sheetnames) - {'Barcodes'}) | {issue}
                assert book.active.title == issue
                sheet = book[issue]
                rows = [r for r in range(6, sheet.max_row + 1) if sheet.cell(r, 2).value is not None]
                assert len(rows) == count
                assert all(issue in sheet.cell(r, 17).value.split('; ') for r in rows)
                assert len(sheet.data_validations.dataValidation) == len(template['Barcodes'].data_validations.dataValidation)
                assert sheet['D6'].value == '=Original brand'
                assert sheet['D6'].data_type == 's'
            finally:
                book.close()
    finally:
        template.close()
    before = {path: path.read_bytes() for path in output.iterdir()}
    with pytest.raises(ValueError, match='Output already exists'):
        create_gtk_issue_files(original, gtk, output, TEMPLATE, ticket_id='00115174')
    assert {path: path.read_bytes() for path in output.iterdir()} == before


def test_separate_files_do_not_publish_partial_batch_on_collision(folder):
    gtk, original = gtk_file(folder), original_file(folder)
    output = folder / 'separate'
    output.mkdir()
    existing = output / 'No_license_MyGS1_2_115174.xlsx'
    existing.write_bytes(b'existing file')
    with pytest.raises(ValueError, match='Output already exists'):
        create_gtk_issue_files(original, gtk, output, TEMPLATE, ticket_id='115174')
    assert list(output.iterdir()) == [existing]
    assert existing.read_bytes() == b'existing file'


def test_template_metadata_and_example_are_ignored_in_all_gtk_tables(folder):
    gtk = gtk_file(folder)
    expected = collect_errors(gtk)
    book = load_workbook(gtk)
    labels = ['\u0631\u0642\u0645 \u0627\u0644\u0628\u0627\u0631\u0643\u0648\u062f \u0627\u0644\u062e\u0627\u0635 \u0628\u0627\u0644\u0645\u0646\u062a\u062c / \u0627\u0644\u0635\u0646\u0641',
              '\u0644\u0627\u0628\u062f \u0623\u0646 \u064a\u0643\u0648\u0646 \u0623\u0631\u0642\u0627\u0645 \u0641\u0642\u0637',
              'Yes', 'Barcode', '6221234567891', '06221234567891']
    for sheet in book:
        headers = [c.value for c in sheet[1]]
        key = 'original_gtin' if sheet.title == 'gtk_check_digit' else 'requested_gtin'
        for value in labels:
            row = [None] * len(headers)
            row[headers.index(key)] = value
            if 'errors' in headers:
                row[headers.index('errors')] = 'Product is inactive'
            sheet.append(row)
    book.save(gtk)
    book.close()
    assert collect_errors(gtk) == expected


def test_unknown_invalid_gtin_is_still_reported(folder):
    gtk = gtk_file(folder)
    book = load_workbook(gtk)
    book['gtk_gi_errors'].append(['NOT-A-GTIN', 'Product is inactive'])
    book.save(gtk)
    book.close()
    with pytest.raises(ValueError, match='Invalid GTK matching key'):
        collect_errors(gtk)


def test_original_metadata_with_blank_labels_is_skipped(folder):
    book = template_book(TEMPLATE)
    sheet = book['Barcodes']
    sheet.title = 'Issues Sheet'
    sheet['A1'] = '# Issues Margin'
    for row in range(2, 6):
        sheet.cell(row, 1).value = None
    for cells in sheet.iter_rows(min_row=6):
        for cell in cells:
            cell.value = None
    for row, gtin in enumerate(('1234567890123', '2234567890123', '3234567890123', '4234567890123'), 6):
        sheet.cell(row, 2, gtin)
        sheet.cell(row, 4, 'Brand')
        sheet.cell(row, 6, 'Device')
        sheet.cell(row, 10, 1)
    original = folder / 'blank-metadata-labels.xlsx'
    book.save(original)
    book.close()
    before = hashlib.sha256(original.read_bytes()).digest()
    result = create_gtk_issue_files(original, gtk_file(folder), folder / 'out', TEMPLATE, ticket_id='test')
    assert result.products == 3
    assert hashlib.sha256(original.read_bytes()).digest() == before
    for path in result.files.values():
        saved = load_workbook(path, read_only=True, data_only=True)
        values = [row[1] for row in saved.active.iter_rows(min_row=6, values_only=True) if row[1] is not None]
        assert values and all(str(value).isdigit() for value in values)
        saved.close()
