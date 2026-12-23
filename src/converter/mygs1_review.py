"""Optional post-submission feedback, matched to actual Ready Excel rows."""
from copy import copy, deepcopy
from dataclasses import dataclass
from pathlib import Path
from io import BytesIO, StringIO
import csv
import unicodedata
import re

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from .config import SOURCE_HEADERS, ALIASES
from .paths import filename_component

from .text import replace_fractions, identifier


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


def issue_columns(source, label):
    """Resolve MyGS1 field labels to unambiguous template columns."""
    key = header_key(label)
    if key.startswith('product'):
        key = key[len('product'):]
    extra = {
        3: ('english brand name', 'Trade Name English', 'English Trade Name'),
        4: ('arabic brand name', 'Trade Name Arabic', 'Arabic Trade Name'),
        5: ('english functional name',), 6: ('arabic functional name',),
        7: ('english variant', 'english variant name'),
        8: ('arabic variant', 'arabic variant name'),
    }
    accepted = {key}
    for index, (name, aliases) in enumerate(zip(SOURCE_HEADERS, ALIASES)):
        keys = {header_key(v) for v in (name, *aliases, *extra.get(index, ()))}
        if key in keys:
            accepted.update(keys)
    columns = [c for c in range(1, source.max_column + 1)
               if header_key(source.cell(1, c).value) in accepted]
    return columns if len(columns) == 1 else []


def missing_row_sku(column, error):
    if header_key(column) not in {'productskunumber', 'skunumber', 'sku', 'skupartnumber', 'productsku'}:
        return None
    match = re.search(r'\bSKU(?:\s+number)?\s+already\s+exists\s+in\s+(?:the\s+)?database\s+(.+?)\s*$',
                      str(error or ''), re.IGNORECASE)
    if not match:
        return None
    sku = match[1].strip()
    if len(sku) >= 2 and sku[0] == sku[-1] and sku[0] in "\"'":
        sku = sku[1:-1]
    return sku or None


def missing_row_gtins(column, error):
    if header_key(column) not in {'productbarcode', 'barcode', 'gtin', 'productgtin'}:
        return []
    return list(dict.fromkeys(re.findall(r'(?<![\w])[0-9]{8,14}(?![\w])', str(error or ''))))


def parse_pasted_errors(value):
    """Parse a tab-separated error table copied from Excel or MyGS1."""
    try:
        rows = list(csv.reader(StringIO(value), delimiter='\t', strict=True))
    except csv.Error as error:
        raise ValueError(f'Cannot read the pasted table: {error}') from error
    columns = None
    entries = []
    for line, row in enumerate(rows, 1):
        if not any(cell.strip() for cell in row):
            continue
        keys = [header_key(cell) for cell in row]
        matches = [[i for i, key in enumerate(keys) if key in aliases] for aliases in HEADER_ALIASES]
        if all(len(found) == 1 for found in matches):
            if columns is not None:
                raise ValueError('Paste one error table only, with one header row.')
            columns = [found[0] for found in matches]
            continue
        if columns is None:
            raise ValueError('Paste the table including Row number, Error Count, Column Name and Error Type headers.')
        # Browser copies can omit the empty leading Row number cell entirely.
        if (columns == [0, 1, 2, 3] and len(row) >= 3
                and re.fullmatch(r'[0-9]+', row[0].strip())
                and (missing_row_sku(row[1], row[2]) or missing_row_gtins(row[1], row[2]))):
            if all(not cell.strip() or re.fullmatch(r'\d+\s+Invalid\s+Lines?', cell.strip(), re.IGNORECASE)
                   for cell in row[3:]):
                # The leading number is Error Count, never an inferred Excel row.
                row = ['', *row[:3]]
        if columns == [0, 1, 2, 3]:
            # A grouped browser row can omit both the row number and error count.
            if len(row) >= 2 and missing_row_gtins(row[0], row[1]) and all(not c.strip() for c in row[2:]):
                row = ['', '', row[0], row[1]]
            # Some reports insert an unlabelled category before Product Barcode.
            if (len(row) >= 5 and re.fullmatch(r'[1-9][0-9]*', row[0].strip())
                    and missing_row_gtins(row[3], row[4])
                    and all(not c.strip() for c in row[5:])):
                row = [row[0], row[1], row[3], row[2].strip() + ': ' + row[4].strip()]
        if len(row) <= max(columns):
            raise ValueError(f'Pasted line {line} has missing columns. Copy the complete error row, including its row number.')
        entry = tuple(row[c].strip() for c in columns)
        if not re.fullmatch(r'[1-9][0-9]*', entry[0]):
            if entry[0] or not (missing_row_sku(entry[2], entry[3]) or missing_row_gtins(entry[2], entry[3])):
                raise ValueError(f'Pasted line {line} needs a valid Excel row number, or a missing-row error containing its SKU or GTINs.')
        if not entry[2] or not entry[3]:
            raise ValueError(f'Pasted line {line} needs a Column Name and Error Type.')
        entries.append(entry)
    if not entries:
        raise ValueError('Paste at least one error row, including the table headers.')
    return entries


def is_upload_action(column, error):
    return (header_key(column) in {'productbarcode', 'barcode', 'gtin', 'productgtin'}
            and bool(re.search(r'\b(?:product\s+)?barcode\s+(?:not\s+exist(?:ed)?|does\s+not\s+exist)\s+in\s+(?:the\s+)?database\b',
                               str(error or ''), re.IGNORECASE)))


def review_error_name(entries):
    names = []
    for entry in entries:
        message = str(entry[3] or '').strip()
        lower = message.casefold()
        if 'barcode' in lower and 'already exists' in lower:
            name = 'Barcode already Exists'
        elif 'barcode' in lower and ('belongs account' in lower or 'belong to' in lower or 'belongs to' in lower):
            name = 'Barcode belongs to another account'
        elif 'sku' in lower and 'already exists' in lower:
            name = 'SKU already Exists'
        else:
            name = message
        if name and name not in names:
            names.append(name)
    return names[0] if len(names) == 1 else 'Multiple Errors'


def _single_sheet_bytes(book, title, output_title=None):
    """Render one template sheet without altering other pending exports."""
    buffer = BytesIO()
    book.save(buffer)
    buffer.seek(0)
    output = load_workbook(buffer)
    try:
        target = output[title]
        for sheet in list(output):
            if sheet is not target:
                output.remove(sheet)
        if output_title is not None:
            target.title = output_title
        target.sheet_state = 'visible'
        output.active = 0
        target.data_validations.dataValidation = [
            rule for rule in target.data_validations.dataValidation
            if rule.type != 'list' or str(rule.formula1 or '').startswith('"')
        ]
        output.defined_names.clear()
        with BytesIO() as result:
            output.save(result)
            return result.getvalue()
    finally:
        output.close()
        buffer.close()


@dataclass(frozen=True)
class ReviewResult:
    path: Path | None
    matched: int
    unmatched: int
    errors: int
    ready: int
    clean_path: Path | None = None
    upload: int = 0


def create_review(ready_path, report_path, output_path, *, sheet_name=None, entries=None,
                  clean_output_path=None, strict_rows=False, name_by_error=False):
    ready_path, output_path = Path(ready_path), Path(output_path)
    report_path = Path(report_path) if report_path is not None else None
    clean_output_path = Path(clean_output_path) if clean_output_path is not None else None
    sources = {ready_path.resolve()}
    if report_path is not None:
        sources.add(report_path.resolve())
    if clean_output_path is not None:
        if clean_output_path.resolve() in sources or clean_output_path.resolve() == output_path.resolve():
            raise ValueError('Choose separate new output filenames; source files must be preserved.')
        if clean_output_path.exists():
            raise ValueError('Clean output already exists. Choose a new filename.')
        if clean_output_path.suffix.lower() != '.xlsx':
            raise ValueError('Save the clean products as an .xlsx workbook.')
    if output_path.resolve() in sources:
        raise ValueError('Choose a new output file; source files must be preserved.')
    if output_path.exists():
        raise ValueError('Output already exists. Choose a new filename.')
    if output_path.suffix.lower() != '.xlsx':
        raise ValueError('Save the review as an .xlsx workbook.')
    report = load_workbook(report_path, data_only=True) if entries is None else None
    book = None
    try:
        if entries is None:
            feedback, header_row, columns = report_layout(report)
            entries = [tuple(row[c] for c in columns)
                       for row in feedback.iter_rows(min_row=header_row + 1, values_only=True)
                       if any(row[c] is not None for c in columns)]
        else:
            entries = list(entries)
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
        first_product = 6 if source.title == 'Barcodes' or header_key(source.cell(1, 1).value) == 'enterdatabelow' else 2
        errors_column = source.max_column + 1
        sku_columns = [c for c in range(1, source.max_column + 1)
                       if header_key(source.cell(1, c).value) in
                       {'skunumber', 'sku', 'skupartnumber', 'productskunumber', 'productsku'}]
        sku_rows = {}
        if len(sku_columns) == 1:
            for r in range(first_product, source.max_row + 1):
                cell = source.cell(r, sku_columns[0])
                sku = identifier(cell.value, cell.number_format)
                if sku:
                    sku_rows.setdefault(sku, []).append(r)
        gtin_rows = {}
        gtin_columns = issue_columns(source, 'Barcode')
        if len(gtin_columns) == 1:
            for r in range(first_product, source.max_row + 1):
                cell = source.cell(r, gtin_columns[0])
                gtin = identifier(cell.value, cell.number_format)
                if gtin:
                    gtin_rows.setdefault(gtin, []).append(r)
        matched, unmatched = set(), 0
        grouped = {}
        upload_rows = set()
        error_entries = [entry for entry in entries if not is_upload_action(entry[2], entry[3])]
        unmatched_rows = []
        for entry in entries:
            raw, count, column, error = entry[:4]
            try:
                number = int(str(raw).strip())
            except (ValueError, TypeError):
                number = None
            numbers = [number] if number is not None else []
            missing = []
            if raw is None or not str(raw).strip():
                sku = missing_row_sku(column, error)
                gtins = missing_row_gtins(column, error)
                lookups = [(sku, sku_rows)] if sku else [(gtin, gtin_rows) for gtin in gtins]
                numbers = []
                for key, index in lookups:
                    candidates = index.get(key, [])
                    if len(candidates) == 1:
                        numbers.append(candidates[0])
                    else:
                        missing.append(('SKU ' if sku else 'GTIN ') + key + ' (missing or duplicate)')
                if not lookups:
                    missing.append('(missing row number or identifier)')
            valid_numbers = [r for r in numbers if r is not None and first_product <= r <= source.max_row
                             and any(source.cell(r, c).value is not None for c in range(1, source.max_column + 1))]
            if missing or len(valid_numbers) != len(numbers) or not valid_numbers:
                unmatched += 1
                unmatched_rows.extend(missing or [str(raw)])
            for number in set(valid_numbers):
                if is_upload_action(column, error):
                    upload_rows.add(number)
                    continue
                matched.add(number)
                names, messages = grouped.setdefault(number, ([], []))
                for value, collected in ((column, names), (error, messages)):
                    text = str(value).strip() if value is not None else ''
                    if text and text not in collected:
                        collected.append(text)
        if strict_rows and unmatched:
            raise ValueError('No files created. These row numbers, SKUs or GTINs do not uniquely identify products in the selected sheet: '
                             + ', '.join(dict.fromkeys(unmatched_rows)) + '. Correct the pasted errors or select the submitted Ready sheet.')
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
        clean_sheet = None
        if upload_rows and clean_output_path is None and ready_rows:
            clean_output_path = output_path.parent / f'Upload_{len(ready_rows)}.xlsx'
        if ready_rows and clean_output_path is not None:
            clean_sheet = book.copy_worksheet(source)
            clean_sheet.title = 'Clean'
            clean_sheet.data_validations = deepcopy(source.data_validations)
            clean_sheet.conditional_formatting = deepcopy(source.conditional_formatting)
            populate(clean_sheet, ready_rows)
        issue_sheet.cell(1, errors_column, 'Errors')
        issue_sheet.column_dimensions[issue_sheet.cell(1, errors_column).column_letter].width = 80
        yellow = PatternFill(fill_type='solid', fgColor='FFFFFF00')
        for dest, original_row in enumerate(issue_rows, first_product):
            names, messages = grouped[original_row]
            for name in names:
                for column in issue_columns(source, name):
                    issue_sheet.cell(dest, column).fill = copy(yellow)
            cell = issue_sheet.cell(dest, errors_column, '\n'.join(messages))
            cell.data_type = 's'
            cell.fill = copy(yellow)
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            cell.alignment = alignment
        ready_count = len(ready_rows)
        if name_by_error:
            label = review_error_name(error_entries)
            output_path = output_path.parent / (filename_component(label) + f'_{len(issue_rows)}.xlsx')
            if clean_output_path is not None:
                clean_output_path = clean_output_path.parent / (('Upload' if upload_rows else 'Clean') + f'_{ready_count}.xlsx')
            for path in ([output_path] if issue_rows else []) + ([clean_output_path] if clean_sheet is not None else []):
                if path.resolve() in sources:
                    raise ValueError('Source files must be preserved. Choose another output folder.')
                if path.exists():
                    raise ValueError(f'Output already exists: {path.name}. Choose another output folder.')
            issue_sheet.title = re.sub(r'[\x00-\x1f\\/*?:\[\]]', '_', label).strip("' ")[:31] or 'Errors'
        exports = [(output_path, _single_sheet_bytes(book, issue_sheet.title))] if issue_rows else []
        if clean_sheet is not None:
            exports.append((clean_output_path, _single_sheet_bytes(book, clean_sheet.title, source.title if upload_rows else None)))
        created = []
        try:
            for path, data in exports:
                with path.open('xb') as stream:
                    created.append(path)
                    stream.write(data)
        except Exception:
            for path in created:
                path.unlink()
            raise
        return ReviewResult(output_path if issue_rows else None, len(matched), unmatched, len(error_entries), ready_count,
                            clean_output_path if clean_sheet is not None else None, len(upload_rows - matched))
    finally:
        if report is not None:
            report.close()
        if book is not None:
            book.close()
