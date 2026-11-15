"""Optional post-submission feedback, matched to actual Ready Excel rows."""
from copy import copy, deepcopy
from dataclasses import dataclass
from pathlib import Path
from io import BytesIO
import unicodedata

from openpyxl import load_workbook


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
        if any(source.cell(r, 15).value is not None for r in range(1, source.max_row + 1)):
            raise ValueError('Column O already contains template data. Errors cannot be placed in O without overwriting it. No output was created.')
        issues = book.create_sheet('MyGS1 Issues')
        for row in feedback:
            for original in row:
                cell = issues.cell(original.row, original.column)
                cell.value = original.value
                cell.data_type = original.data_type
                if original.has_style:
                    cell._style = copy(original._style)
                cell.number_format = original.number_format
        for key, dimension in feedback.column_dimensions.items():
            issues.column_dimensions[key].width = dimension.width
        review = book.create_sheet('MyGS1 Review')
        review.append(['Issue', 'Ready Row', 'Match Status', 'Error Count', 'Column Name', 'Error Type'] +
                      [source.cell(1, c).value for c in range(1, source.max_column + 1)])
        matched, unmatched = set(), 0
        grouped = {}
        for entry in entries:
            raw, count, column, error = entry[:4]
            try:
                number = int(str(raw).strip())
            except (ValueError, TypeError):
                number = None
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
            values = [f'{column}: {error}', raw, 'Matched' if valid else 'Unmatched row', count, column, error]
            target_row = review.max_row + 1
            for c, value in enumerate(values, 1):
                cell = review.cell(target_row, c, value)
                if isinstance(value, str):
                    cell.data_type = 's'
            if valid:
                for c in range(1, source.max_column + 1):
                    original = source.cell(number, c)
                    cell = review.cell(target_row, c + 6, original.value)
                    cell.data_type = original.data_type
                    cell._style = copy(original._style)
        review.freeze_panes = 'G2'
        review.auto_filter.ref = review.dimensions
        for c in range(1, review.max_column + 1):
            review.column_dimensions[review.cell(1, c).column_letter].width = 24 if c != 1 else 55
        # Keep the submitted sheet as evidence; create two template-based splits.
        ready_sheet = book.copy_worksheet(source)
        ready_sheet.title = 'Ready to Upload'
        issue_sheet = book.copy_worksheet(source)
        issue_sheet.title = 'MyGS1 Issue'
        for target in (ready_sheet, issue_sheet):
            target.data_validations = deepcopy(source.data_validations)
            target.conditional_formatting = deepcopy(source.conditional_formatting)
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
                    cell = target.cell(dest, c, original.value)
                    cell.data_type = original.data_type
                    cell._style = copy(original._style)
                    cell.hyperlink = copy(original.hyperlink)
                    cell.comment = copy(original.comment)
        ready_rows = [r for r in product_rows if r not in matched]
        issue_rows = [r for r in product_rows if r in matched]
        populate(ready_sheet, ready_rows)
        populate(issue_sheet, issue_rows)
        issue_sheet.cell(1, 15, 'Errors')
        issue_sheet.column_dimensions['O'].width = 80
        for dest, original_row in enumerate(issue_rows, first_product):
            names, messages = grouped[original_row]
            cell = issue_sheet.cell(dest, 15, 'Column Name: ' + ', '.join(names) +
                                    '; Error Type: ' + ', '.join(messages))
            cell.data_type = 's'
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            cell.alignment = alignment
        ready_count = len(ready_rows)
        book.active = book.index(ready_sheet)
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
