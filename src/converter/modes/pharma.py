"""Explicit Pharma adapter; product examples are not authoritative references."""
from pathlib import Path
from functools import lru_cache
from datetime import datetime
from .general import template_book
from ..config import SOURCE_HEADERS

LABEL = 'Pharma'
ENABLED = True
DESCRIPTION = 'Select a Pharma reference template.'
TEMPLATES = ()
FORMATS = {'upload': 'Pharma Upload Template', 'gi': 'GI Template'}
EXTRA = ('Drug Registration Number', 'Drug Registration Date', 'Product Type', 'Dosage Form', 'Pack Info English', 'Pack Info Arabic')
HEADERS = ('Enter Data Below:', 'Barcode', 'Type', 'Trade Name English', 'Trade Name Arabic', *SOURCE_HEADERS[5:], *EXTRA)


def format_registration_date(cell):
    """Store valid date text as an Excel date, displayed day/month/year."""
    if isinstance(cell.value, str) and cell.value.strip():
        try:
            cell.value = datetime.strptime(cell.value.strip(), '%d/%m/%Y')
        except ValueError:
            pass  # Keep invalid source evidence in feedback exports.
    cell.number_format = 'dd/mm/yyyy'


def configured_reference(root):
    """Only a deliberately named reference is automatically used; never a product example."""
    path = Path(root) / 'src' / 'Reference' / 'Pharma Upload Template.xlsx'
    return path if path.is_file() else None


def inspect_template(path):
    if not path or not Path(path).is_file():
        raise ValueError('Select a Pharma reference template.')
    resolved=Path(path).resolve()
    stat=resolved.stat()
    return _inspect_template(str(resolved),stat.st_mtime_ns,stat.st_size)


@lru_cache(maxsize=8)
def _inspect_template(path,modified,size):
    book = template_book(path)
    try:
        matches = [s for s in book if tuple(c.value for c in s[1][:22]) == HEADERS and s.max_column == 22]
        if len(matches) != 1:
            raise ValueError('Confirm Pharma output mapping: expected the inspected 22-column Pharma layout.')
        sheet = matches[0]
        if sheet.cell(4,1).value != 'Mandatory?' or not str(sheet.cell(5,1).value).startswith('Examples'):
            raise ValueError('Confirm Pharma metadata: expected mandatory row 4, examples row 5, products from row 6.')
        flags = [str(sheet.cell(4,c).value).strip().lower() for c in range(2,23)]
        if any(v not in ('yes','no') for v in flags):
            raise ValueError('Confirm Pharma mandatory-field instructions (Yes/No).')
        for title in ('UnitOfMeasure DropDown Values','GPC DropDown Values','countries DeopDownValues'):
            if title not in book:
                raise ValueError(f'Pharma reference is missing {title}.')
        if 'Source table' not in book or any(name not in book.defined_names for name in ('drugs_list','exporters_list','new_exporters_tbl')):
            raise ValueError('Confirm Pharma Product Type and Dosage Form lookup configuration: Source table and drug dropdown named ranges are required.')
        if book.defined_names['drugs_list'].attr_text != "'Source table'!$A$2:$J$2" or book.defined_names['new_exporters_tbl'].attr_text != "'Source table'!$A$3:$J$1088":
            raise ValueError('Confirm Pharma drug dropdown mappings: lookup ranges differ from the inspected Source table layout.')
        if any(cell.data_type=='f' for row in sheet.iter_rows(min_row=6) for cell in row):
            raise ValueError('Confirm Pharma formula output mappings: this reference has product-row formulas outside the inspected layout.')
        return sheet.title, [c for c in range(2,23) if flags[c-2]=='yes']
    finally:
        book.close()


def configuration_reason(template, output_format):
    try:
        inspect_template(template)
        if output_format not in FORMATS:
            return 'Select a Pharma output format.'
    except Exception as error:
        return str(error)
    return ''


def descriptions(*values):
    from ..text import text
    return tuple(text(v) for v in values)


def arabic_name(*values):
    return ' '.join(filter(None, descriptions(*values)))


def convert(path, options, template):
    from ..pharma_conversion import convert as process
    return process(path, options, template)
