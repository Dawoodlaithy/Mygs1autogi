"""Optional post-submission feedback, matched to actual Ready Excel rows."""
from copy import copy, deepcopy
from dataclasses import dataclass
from pathlib import Path
from io import BytesIO
import unicodedata
import re

from openpyxl import load_workbook

from .text import replace_fractions


HEADERS = ('Row number', 'Error Count', 'Column Name', 'Error Type')


def header_key(value):
    text = unicodedata.normalize('NFKC', str(value or '')).casefold()
    return ''.join(c for c in text if c.isalnum())


HEADER_ALIASES = (
    {'rownumber', 'rowno', 'row', 'linenumber', 'lineno'},
    {'errorcount', 'errorscount', 'numberoferrors', 'errors'},
    {'columnname', 'column', 'fieldname', 'field'},
    {'errortype', 'errormessage', 'errordescription', 'error'},
)


def report_layout(report):
    candidates = []
    for sheet in report:
        for row in sheet.iter_rows(max_row=min(sheet.max_row, 100)):
            keys = [header_key(cell.value) for cell in row]
            matches = [[i for i, key in enumerate(keys) if key in aliases] for aliases in HEADER_ALIASES]
            if all(len(columns) == 1 for columns in matches):
                candidates.append((sheet, row[0].row, [columns[0] for columns in matches]))
    if len(candidates) > 1:
        raise ValueError('Multiple MyGS1 error tables found. Select a report containing one error table.')
    if not candidates:
        raise ValueError('No MyGS1 error table found. Select the returned issue report, not the Ready workbook. '
                         'Expected Row number, Error Count, Column Name and Error Type (column order and header row may vary).')
    return candidates[0]


@dataclass(frozen=True)
class ReviewResult:
    path: Path
    matched: int
    unmatched: int
    errors: int
    ready: int


def create_review(ready_path, report_path, output_path, *, sheet_name=None):
    ready_path, report_path, output_path = map(Path, (ready_path, report_path, output_path))
    if output_path.resolve() in {ready_path.resolve(), report_path.resolve()}:
        raise ValueError('Choose a new output file; source files must be preserved.')
    if output_path.exists():
        raise ValueError('Output already exists. Choose a new filename.')
    if output_path.suffix.lower() != '.xlsx':
        raise ValueError('Save the review as an .xlsx workbook.')
    report = load_workbook(report_path, data_only=True)
    book = None
    try:
        feedback, header_row, columns = report_layout(report)
        entries = [tuple(row[c] for c in columns)
                   for row in feedback.iter_rows(min_row=header_row + 1, values_only=True)
                   if any(row[c] is not None for c in columns)]
        if not entries:
            raise ValueError('The MyGS1 issue report contains no error rows.')
        book = load_workbook(ready_path)
        if sheet_name:
            source = book[sheet_name]
        else:
            candidates = [book[n] for n in ('Barcodes', 'GI_template') if n in book]
            if len(candidates) != 1:
                raise ValueError('Choose the Ready worksheet containing the submitted products.')
            source = candidates[0]
        if any(n in book for n in ('MyGS1 Issues', 'MyGS1 Review', 'Ready to Upload', 'MyGS1 Issue')):
            raise ValueError('This workbook already contains MyGS1 review sheets. Select the original Ready file.')
        first_product = 6 if source.title == 'Barcodes' else 2
        errors_column = source.max_column + 1
        barcode_columns = [c for c in range(1, source.max_column + 1)
                           if header_key(source.cell(1, c).value) in
                           {'barcode', 'productbarcode', 'gtin', 'productgtin'}]
        barcode_rows = {}
        if len(barcode_columns) == 1:
            for r in range(first_product, source.max_row + 1):
                value = source.cell(r, barcode_columns[0]).value
                barcode = str(value).strip() if value is not None else ''
                if re.fullmatch(r'[0-9]+', barcode):
                    barcode_rows.setdefault(barcode, []).append(r)
        matched, unmatched = set(), 0
        grouped = {}
        for entry in entries:
            raw, count, column, error = entry[:4]
            try:
                number = int(str(raw).strip())
            except (ValueError, TypeError):
                number = None
            if raw is None or not str(raw).strip():
                tokens = re.findall(r'(?<!\w)[0-9]+(?!\w)', str(error or ''))
                candidates = {r for token in tokens for r in barcode_rows.get(token, [])}
                if len(candidates) == 1:
                    number = candidates.pop()
            valid = (number is not None and first_product <= number <= source.max_row and
                     any(source.cell(number, c).value is not None for c in range(1, source.max_column + 1)))
            if valid:
                matched.add(number)
                names, messages = grouped.setdefault(number, ([], []))
                for value, collected in ((column, names), (error, messages)):
                    text = str(value).strip() if value is not None else ''
                    if text and text not in collected:
                        collected.append(text)
            else:
                unmatched += 1
        issue_sheet = book.copy_worksheet(source)
        issue_sheet.title = 'MyGS1 Issue'
        issue_sheet.data_validations = deepcopy(source.data_validations)
        issue_sheet.conditional_formatting = deepcopy(source.conditional_formatting)
        product_rows = [r for r in range(first_product, source.max_row + 1)
                        if any(source.cell(r, c).value is not None for c in range(1, source.max_column + 1))]
        def populate(target, rows):
            # Copy values/styles from original rows so compaction retains formatting.
            for r in range(first_product, source.max_row + 1):
                if r in target.row_dimensions:
                    del target.row_dimensions[r]
                for c in range(1, source.max_column + 1):
                    cell = target.cell(r, c)
                    cell.value = None
                    cell.hyperlink = None
                    cell.comment = None
            for dest, original_row in enumerate(rows, first_product):
                target.row_dimensions[dest] = copy(source.row_dimensions[original_row])
                target.row_dimensions[dest].index = dest
                for c in range(1, source.max_column + 1):
                    original = source.cell(original_row, c)
                    value = original.value if original.data_type == 'f' else replace_fractions(original.value)
                    cell = target.cell(dest, c, value)
                    cell.data_type = original.data_type
                    cell._style = copy(original._style)
                    cell.hyperlink = copy(original.hyperlink)
                    cell.comment = copy(original.comment)
        ready_rows = [r for r in product_rows if r not in matched]
        issue_rows = [r for r in product_rows if r in matched]
        populate(issue_sheet, issue_rows)
        issue_sheet.cell(1, errors_column, 'Errors')
        issue_sheet.column_dimensions[issue_sheet.cell(1, errors_column).column_letter].width = 80
        for dest, original_row in enumerate(issue_rows, first_product):
            names, messages = grouped[original_row]
            cell = issue_sheet.cell(dest, errors_column, 'Column Name: ' + ', '.join(names) +
                                    '; Error Type: ' + ', '.join(messages))
            cell.data_type = 's'
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            cell.alignment = alignment
        ready_count = len(ready_rows)
        for sheet in list(book):
            if sheet is not issue_sheet:
                book.remove(sheet)
        issue_sheet.sheet_state = 'visible'
        book.active = 0
        # Lookup sheets are intentionally excluded from this single-sheet export.
        # Keep inline dropdowns; remove list rules whose ranges no longer exist.
        issue_sheet.data_validations.dataValidation = [
            rule for rule in issue_sheet.data_validations.dataValidation
            if rule.type != 'list' or str(rule.formula1 or '').startswith('"')
        ]
        book.defined_names.clear()
        # Exclusive creation prevents overwriting another output, including concurrent runs.
        with BytesIO() as buffer:
            book.save(buffer)
            with output_path.open('xb') as stream:
                stream.write(buffer.getvalue())
        return ReviewResult(output_path, len(matched), unmatched, len(entries), ready_count)
    finally:
        report.close()
        if book is not None:
            book.close()
