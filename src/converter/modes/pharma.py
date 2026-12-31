"""Explicit Pharma adapter; product examples are not authoritative references."""
from pathlib import Path
from functools import lru_cache
from datetime import datetime, date
from openpyxl.utils.datetime import from_excel, WINDOWS_EPOCH
import re
from .general import template_book
from ..config import SOURCE_HEADERS
from ..text import text

LABEL = 'Pharma'
ENABLED = True
DESCRIPTION = 'Select a Pharma reference template.'
TEMPLATES = ()
FORMATS = {'upload': 'Pharma Upload Template', 'gi': 'GI Template'}
EXTRA = ('Drug Registration Number', 'Drug Registration Date', 'Product Type', 'Dosage Form', 'Pack Info English', 'Pack Info Arabic')
HEADERS = ('Enter Data Below:', 'Barcode', 'Type', 'Trade Name English', 'Trade Name Arabic', *SOURCE_HEADERS[5:], *EXTRA)


def _solid_form(value):
    """Only compare explicit, unambiguous tablet and capsule descriptions."""
    words = set(re.findall(r'\w+', text(value).casefold()))
    tablets = words.intersection(('tablet', 'tablets', 'قرص', 'أقراص', 'اقراص'))
    capsules = words.intersection(('capsule', 'capsules', 'كبسولة', 'كبسولات'))
    if bool(tablets) != bool(capsules):
        return 'tablet' if tablets else 'capsule'


def consistency_reviews(records):
    reviews = {}
    names = {}
    for number, row in records.items():
        messages = []
        for i in (3, 5, 7, 20):
            if any(c.isalpha() and '\u0600' <= c <= '\u06ff' for c in text(row[i])):
                messages.append(f'Arabic letters in {HEADERS[i]}: {row[i]}')
        expected = _solid_form(row[19])
        if expected:
            for i in (7, 8, 20, 21):
                actual = _solid_form(row[i])
                if actual and actual != expected:
                    messages.append(f'{HEADERS[i]} indicates {actual}, but Dosage Form is {row[19]}')
        if messages:
            reviews[number] = messages
        english, arabic = (' '.join(text(v).casefold().split()) for v in row[3:5])
        if english and arabic:
            names.setdefault(arabic, set()).add(english)
    for number, row in records.items():
        arabic = ' '.join(text(row[4]).casefold().split())
        if text(row[3]) and len(names.get(arabic, ())) > 1:
            reviews.setdefault(number, []).append(
                f'Trade Name Arabic "{row[4]}" has multiple English names: ' + ', '.join(sorted(names[arabic])))
    return reviews


def registration_cell_value(value, epoch=WINDOWS_EPOCH):
    """Decode numeric Excel cells only in the mapped registration date column."""
    if type(value) in (int, float) and 10000 <= value < 100000 and int(value) == value:
        try:
            parsed = from_excel(value, epoch)
            # Untyped early serials can also be IDs. Keep them for manual review.
            return parsed if parsed.year >= 1950 else value
        except OverflowError:
            pass
    return value


UNDER_HEADERS = HEADERS[:16] + EXTRA[2:]
UNDER_FILE = 'Products-with-Barcode-Exporter-UnderCreation.xlsx'


def parse_registration_date(value, epoch=WINDOWS_EPOCH):
    """Read day-first dates, ISO dates and English month names without guessing."""
    if value is None or isinstance(value, str) and not value.strip():
        return None
    value = registration_cell_value(value, epoch)
    if isinstance(value, datetime):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if not isinstance(value, str):
        raise ValueError('Invalid Drug Registration Date')
    value = value.strip()
    numeric = re.fullmatch(r'([0-9]{1,4})[^0-9]+([0-9]{1,2})[^0-9]+([0-9]{1,4})', value)
    if numeric:
        first, month, last = numeric.groups()
        if len(first) == 4 and len(last) <= 2:
            year, day = first, last
        elif len(last) == 4 and len(first) <= 2:
            day, year = first, last
        else:
            raise ValueError('Invalid Drug Registration Date')
        return datetime(int(year), int(month), int(day))
    named = re.fullmatch(r'([0-9]{1,2})[\s./\-]+([A-Za-z]+)[\s./\-]+([0-9]{4})', value)
    if named:
        months = ('january', 'february', 'march', 'april', 'may', 'june',
                  'july', 'august', 'september', 'october', 'november', 'december')
        month_name = named[2].casefold()
        for month, name in enumerate(months, 1):
            if month_name in (name, name[:3]):
                return datetime(int(named[3]), month, int(named[1]))
    raise ValueError('Invalid Drug Registration Date')


def normalize_registration_date(value, epoch=WINDOWS_EPOCH):
    try:
        return parse_registration_date(value, epoch)
    except ValueError:
        return value  # Retain invalid evidence for correction in the issue file.


def registration_date_error(value, today=None):
    try:
        parsed = parse_registration_date(value)
    except ValueError:
        return 'Invalid Drug Registration Date'
    if parsed is not None and parsed.date() > (today or date.today()):
        return 'Drug Registration Date exceeds today'
    return None


def format_registration_date(cell, epoch=WINDOWS_EPOCH):
    """Store real Excel dates and display UK day/month/year formatting."""
    cell.value = normalize_registration_date(cell.value, epoch)
    cell.number_format = 'General' if isinstance(cell.value, (int, float)) else 'dd/mm/yyyy'


def configured_reference(root):
    """Only a deliberately named reference is automatically used; never a product example."""
    path = Path(root) / 'src' / 'Reference' / 'Pharma Upload Template.xlsx'
    if path.is_file():
        return path
    barcode_template = path.with_name('Products-with-Barcode-Pharma.xlsx')
    return barcode_template if barcode_template.is_file() else None


def inspect_template(path):
    if not path or not Path(path).is_file():
        raise ValueError('Select a Pharma reference template.')
    resolved=Path(path).resolve()
    stat=resolved.stat()
    return _inspect_template(str(resolved),stat.st_mtime_ns,stat.st_size)[:2]


def template_width(path):
    resolved = Path(path).resolve()
    stat = resolved.stat()
    return _inspect_template(str(resolved), stat.st_mtime_ns, stat.st_size)[2]


@lru_cache(maxsize=8)
def _inspect_template(path,modified,size):
    book = template_book(path)
    try:
        matches = [s for s in book if tuple(c.value for c in s[1]) in (HEADERS, UNDER_HEADERS)]
        if len(matches) != 1:
            raise ValueError('Confirm Pharma output mapping: expected a 22 or 20 column Pharma layout.')
        sheet = matches[0]
        if sheet.cell(4,1).value != 'Mandatory?' or not str(sheet.cell(5,1).value).startswith('Examples'):
            raise ValueError('Confirm Pharma metadata: expected mandatory row 4, examples row 5, products from row 6.')
        flags = [str(sheet.cell(4,c).value).strip().lower() for c in range(2,sheet.max_column+1)]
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
        return sheet.title, [c for c in range(2,sheet.max_column+1) if flags[c-2]=='yes'], sheet.max_column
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
