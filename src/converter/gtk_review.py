"""Collect GTK feedback and return affected original products in MyGS1 format."""
import ast
from collections import Counter
from copy import copy, deepcopy
from dataclasses import dataclass
from io import BytesIO
import json
from pathlib import Path
import re
import uuid

from openpyxl import load_workbook
from openpyxl.styles import Alignment

from .export import write_value
from .flexible import FlexibleSource
from .modes.general import template_book
from .paths import filename_component, require_ticket
from .source import SourceError
from .text import clean_gtin, gtin_comparison_key, text, normalize


def issue_sheet_name(issue, count, used):
    """Keep counts visible within Excel's title limit and avoid name collisions."""
    label = re.sub(r'[\x00-\x1f\\/*?:\[\]]', '_', issue).strip("' ") or 'Issue'
    suffix = f' ({count})'
    number = 1
    while True:
        discriminator = '' if number == 1 else f' {number}'
        title = label[:31 - len(suffix) - len(discriminator)].rstrip("' ") + discriminator + suffix
        if title.casefold() not in {name.casefold() for name in used}:
            return title
        number += 1


def gtin_key(value):
    value = clean_gtin(value)
    if not value or not value.isdigit() or len(value) > 14:
        raise ValueError(f'Invalid GTK matching key: {value!r}')
    return gtin_comparison_key(value)


def _messages(value):
    """Read JSON or Python-style exported structures without executing them."""
    if value is None or value == '':
        return []
    if isinstance(value, str):
        raw = value.strip()
        if raw.startswith(('[', '{')):
            try:
                value = json.loads(raw)
            except (ValueError, TypeError):
                try:
                    value = ast.literal_eval(raw)
                except (ValueError, SyntaxError):
                    return [('', raw)]
        else:
            return [('', raw)]
    if isinstance(value, list):
        return [entry for item in value for entry in _messages(item)]
    if isinstance(value, dict):
        if 'errors' in value:
            return _messages(value['errors'])
        return [(text(value.get('errorCode')), text(value.get('message')))]
    return [('', str(value))]


_TEMPLATE_GTIN_LABELS = {
    normalize(value) for value in (
        'Barcode', 'GTIN', 'Yes', 'No',
        '\u0631\u0642\u0645 \u0627\u0644\u0628\u0627\u0631\u0643\u0648\u062f \u0627\u0644\u062e\u0627\u0635 \u0628\u0627\u0644\u0645\u0646\u062a\u062c / \u0627\u0644\u0635\u0646\u0641',
        '\u0644\u0627\u0628\u062f \u0623\u0646 \u064a\u0643\u0648\u0646 \u0623\u0631\u0642\u0627\u0645 \u0641\u0642\u0637',
    )
}


def template_gtin_entry(value):
    """Ignore only known template labels and the designated example GTIN."""
    return normalize(value) in _TEMPLATE_GTIN_LABELS or text(value).lstrip('0') == '6221234567891'


def collect_errors(path):
    required = {
        'gtk_check_digit': {'original_gtin', 'status'},
        'gtk_grp_licences': {'requested_gtin', 'licenceKey', 'licenceStatus'},
        'gtk_gi_errors': {'requested_gtin', 'errors'},
        'gtk_grp': {'requested_gtin', 'validationErrors', 'gtinRecordStatus'},
    }
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        tables = {}
        for name, columns in required.items():
            if name not in book:
                raise ValueError(f'GTK output is missing worksheet {name}.')
            rows = iter(book[name].values)
            headers = next(rows, ())
            if not columns.issubset(headers):
                raise ValueError(f'GTK worksheet {name} is missing required columns: {sorted(columns - set(headers))}')
            key_column = headers.index('original_gtin' if name == 'gtk_check_digit' else 'requested_gtin')
            tables[name] = [dict(zip(headers, row)) for row in rows
                            if any(v is not None for v in row) and not template_gtin_entry(row[key_column])]
        errors, requested, licensed = {}, set(), set()

        def add(value, label):
            key = gtin_key(value)
            requested.add(key)
            if label and label not in errors.setdefault(key, []):
                errors[key].append(label)

        def add_messages(gtin, value):
            for code, message in _messages(value):
                lower = message.casefold()
                if lower == 'product is unassigned':
                    continue
                if code == 'E002' or 'check digit' in lower and ('incorrect' in lower or 'invalid' in lower):
                    label = 'Invalid check digit'
                elif code == 'E039' or lower in {'no license', 'no licence'}:
                    label = 'No license'
                elif lower in {'product is inactive', 'inactive'}:
                    label = 'Inactive'
                else:
                    label = message or code
                add(gtin, label)

        for row in tables['gtk_check_digit']:
            requested.add(gtin_key(row['original_gtin']))
            if text(row['status']).casefold() == 'invalid check digit':
                add(row['original_gtin'], 'Invalid check digit')
        for row in tables['gtk_grp_licences']:
            key = gtin_key(row['requested_gtin'])
            requested.add(key)
            if text(row['licenceKey']).casefold() not in {'', 'null', 'none'}:
                licensed.add(key)
            if text(row['licenceStatus']).upper() == 'INACTIVE':
                add(row['requested_gtin'], 'Inactive')
        for row in tables['gtk_gi_errors']:
            requested.add(gtin_key(row['requested_gtin']))
            add_messages(row['requested_gtin'], row['errors'])
        for row in tables['gtk_grp']:
            requested.add(gtin_key(row['requested_gtin']))
            if text(row['gtinRecordStatus']).upper() == 'INACTIVE':
                add(row['requested_gtin'], 'Inactive')
            add_messages(row['requested_gtin'], row['validationErrors'])
        for key in sorted(requested - licensed):
            add(key, 'No license')
        return {key: labels for key, labels in errors.items() if labels}
    finally:
        book.close()


@dataclass(frozen=True)
class GTKReviewResult:
    path: Path
    products: int
    counts: dict


@dataclass(frozen=True)
class GTKIssueFilesResult:
    files: dict
    products: int
    counts: dict


def create_gtk_issue_files(original_path, gtk_path, output_dir, template_path, *,
                           ticket_id, sheet_selector=None, mapping_selector=None):
    """Export one full MyGS1 workbook per issue, preserving existing outputs."""
    ticket = filename_component(require_ticket(ticket_id).strip(), 'Ticket', 40)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    cache = Path(__file__).resolve().parents[1] / '.cache'
    staging = cache / ('gtk-export-' + uuid.uuid4().hex)
    staging.mkdir(parents=True)
    combined_path = staging / 'combined.xlsx'
    created = []
    try:
        result = create_gtk_review(original_path, gtk_path, combined_path, template_path,
                                   sheet_selector=sheet_selector, mapping_selector=mapping_selector)
        combined = load_workbook(combined_path)
        try:
            issue_titles = [name for name in combined.sheetnames
                            if combined[name].cell(1, 2).value == 'Barcode']
        finally:
            combined.close()
        categories = [label for label in ('Invalid check digit', 'Inactive', 'No license') if label in result.counts]
        categories.extend(label for label in result.counts if label not in categories)
        if len(issue_titles) != len(categories):
            raise ValueError('GTK issue sheet count does not reconcile; no output was created.')
        files, pending, used = {}, [], set()
        for label, title in zip(categories, issue_titles):
            count = result.counts[label]
            stem = filename_component(label.replace(' ', '_'))
            name = f'{stem}_MyGS1_{count}_{ticket}.xlsx'
            number = 2
            while name.casefold() in used:
                name = f'{stem}_{number}_MyGS1_{count}_{ticket}.xlsx'
                number += 1
            used.add(name.casefold())
            target = output_dir / name
            if target.exists():
                raise ValueError(f'Output already exists: {target.name}. Choose another output folder.')
            book = load_workbook(combined_path)
            try:
                for other in issue_titles:
                    if other != title:
                        book.remove(book[other])
                sheet = book[title]
                # The filename carries count and ticket; the product tab carries the issue.
                sheet.title = title.rsplit(' (', 1)[0]
                book.active = book.sheetnames.index(sheet.title)
                staged = staging / name
                book.save(staged)
                checked = load_workbook(staged, read_only=True, data_only=True)
                try:
                    product_sheet = checked[sheet.title]
                    actual = sum(product_sheet.cell(row, 2).value is not None
                                 for row in range(6, product_sheet.max_row + 1))
                    if actual != count:
                        raise ValueError(f'GTK product count does not reconcile for {label}.')
                finally:
                    checked.close()
            finally:
                book.close()
            files[label] = target
            pending.append((staged, target))
        for staged, target in pending:
            with target.open('xb') as stream:
                created.append(target)
                stream.write(staged.read_bytes())
        return GTKIssueFilesResult(files, result.products, result.counts)
    except Exception:
        # Only files exclusively created by this invocation may be rolled back.
        for target in created:
            target.unlink(missing_ok=True)
        raise
    finally:
        for path in staging.iterdir():
            path.unlink()
        staging.rmdir()


def create_gtk_review(original_path, gtk_path, output_path, template_path, *,
                      sheet_selector=None, mapping_selector=None):
    original_path, gtk_path, output_path, template_path = map(
        Path, (original_path, gtk_path, output_path, template_path))
    if output_path.suffix.lower() != '.xlsx':
        raise ValueError('Save the GTK errors as an .xlsx workbook.')
    if output_path.resolve() in {p.resolve() for p in (original_path, gtk_path, template_path)}:
        raise ValueError('Choose a new output file; source files must be preserved.')
    if output_path.exists():
        raise ValueError('Output already exists. Choose a new filename.')
    if original_path.resolve() == gtk_path.resolve():
        raise ValueError('The original input and GTK output must be different files. '
                         'Select the original product workbook, for example Input/35820.xlsx, in the second picker.')
    errors = collect_errors(gtk_path)
    if not errors:
        raise ValueError('No qualifying GTK errors found. Unassigned-only products are excluded.')
    try:
        source = FlexibleSource(original_path, sheet_selector=sheet_selector, mapping_selector=mapping_selector)
    except SourceError as error:
        if 'No populated product table' in str(error):
            raise ValueError(
                f'No original product table was found in {original_path.name}. '
                'In the second file picker, select the original input workbook '
                '(for example Input/35820.xlsx). GI_Ready exports and GTK output '
                'are not original input workbooks. No output was created.'
            ) from error
        raise
    book = None
    try:
        matches = {}
        for product in source.products:
            if not text(product.values[1]):
                continue
            key = gtin_key(product.values[1])
            if key not in errors:
                continue
            if key in matches:
                raise ValueError(f'Multiple original product rows match GTIN {key}. Resolve duplicates before exporting.')
            matches[key] = product
        missing = sorted(set(errors) - matches.keys())
        if missing:
            raise ValueError('GTK error GTINs were not found in the original input: ' + ', '.join(missing))
        book = template_book(template_path)
        if 'Barcodes' not in book:
            raise ValueError('Select the MyGS1 product template containing Barcodes.')
        sheet = book['Barcodes']
        if sheet.cell(1, 2).value != 'Barcode' or sheet.cell(4, 1).value != 'Mandatory?':
            raise ValueError('The MyGS1 template must use the confirmed layout with products starting at row 6.')
        if sheet.max_column > 17 or sheet.cell(1, 17).value not in (None, 'Issues'):
            raise ValueError('Column Q must be available for Issues in the MyGS1 template.')
        sheet.title = 'GTK Errors'
        styles = {c: copy(sheet.cell(6, c)._style) for c in range(1, 18)}
        for row in sheet.iter_rows(min_row=6):
            for cell in row:
                cell.value = None
                cell.comment = None
                cell.hyperlink = None
        for row, label in enumerate(('Issues', 'Business-facing issue details',
                                     "Combined issues separated by ';'", 'No', 'Example issue summary'), 1):
            write_value(sheet.cell(row, 17), label)
        sheet.column_dimensions['Q'].width = 65
        expected = []
        for target, (key, product) in enumerate(sorted(matches.items(), key=lambda item: item[1].row), 6):
            for field in range(16):
                col = source.columns[field]
                value = source.raw_rows[product.row][col - 1] if col else None
                cell = sheet.cell(target, field + 1)
                cell._style = copy(styles[field + 1])
                write_value(cell, value)
            write_value(sheet.cell(target, 2), text(product.values[1]))
            sheet.cell(target, 2).number_format = '@'
            write_value(sheet.cell(target, 17), '; '.join(errors[key]))
            sheet.cell(target, 17).alignment = Alignment(wrap_text=True, vertical='top')
            sheet.row_dimensions[target].height = 60
            expected.append(tuple(sheet.cell(target, c).value for c in range(1, 18)))
        counts = dict(Counter(label for labels in errors.values() for label in labels))
        ordered = sorted(matches.items(), key=lambda item: item[1].row)
        categories = [label for label in ('Invalid check digit', 'Inactive', 'No license') if label in counts]
        categories.extend(label for label in counts if label not in categories)
        expected_sheets = {}
        for label in categories:
            target_sheet = book.copy_worksheet(sheet)
            target_sheet.title = issue_sheet_name(label, counts[label], book.sheetnames)
            target_sheet.data_validations = deepcopy(sheet.data_validations)
            target_sheet.conditional_formatting = deepcopy(sheet.conditional_formatting)
            for row in target_sheet.iter_rows(min_row=6):
                for cell in row:
                    cell.value = None
                    cell.comment = None
                    cell.hyperlink = None
            selected = [values for (key, _), values in zip(ordered, expected) if label in errors[key]]
            for row, values in enumerate(selected, 6):
                for col, value in enumerate(values, 1):
                    cell = target_sheet.cell(row, col)
                    cell._style = copy(styles[col])
                    write_value(cell, value)
                target_sheet.cell(row, 2).number_format = '@'
                target_sheet.cell(row, 17).alignment = Alignment(wrap_text=True, vertical='top')
                target_sheet.row_dimensions[row].height = 60
            expected_sheets[target_sheet.title] = selected
        book.remove(sheet)
        book.active = book.sheetnames.index(next(iter(expected_sheets)))
        with BytesIO() as buffer:
            book.save(buffer)
            buffer.seek(0)
            verified = load_workbook(buffer, read_only=True, data_only=False)
            try:
                for title, wanted in expected_sheets.items():
                    actual = [row for row in verified[title].iter_rows(min_row=6, max_col=17, values_only=True)
                              if any(value is not None for value in row)]
                    if actual != wanted:
                        raise ValueError(f'GTK export verification failed for {title}; no output was created.')
            finally:
                verified.close()
            with output_path.open('xb') as stream:
                stream.write(buffer.getvalue())
        return GTKReviewResult(output_path, len(matches), counts)
    finally:
        source.close()
        if book is not None:
            book.close()
