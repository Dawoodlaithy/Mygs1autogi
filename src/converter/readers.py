"""Read-only input adapters normalized to the shared worksheet interface."""
import csv
from io import StringIO
from pathlib import Path
from openpyxl import Workbook, load_workbook
from .source import SourceError

EXTENSIONS = ('.xlsx', '.xlsm', '.xls', '.xlsb', '.csv')


def read_csv_sheet(path, sheet):
    raw = path.read_bytes()
    if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
        content = raw.decode('utf-16')
    else:
        try:
            content = raw.decode('utf-8-sig')
        except UnicodeDecodeError:
            content = raw.decode('cp1256')
    stream = StringIO(content, newline='')
    first = stream.readline().rstrip('\r\n')
    if len(first) == 5 and first.lower().startswith('sep=') and first[-1] in ',;\t':
        delimiter = first[-1]
    else:
        stream.seek(0)
        try:
            delimiter = csv.Sniffer().sniff(first, delimiters=',;\t').delimiter
        except csv.Error:
            delimiter = ','
    for r, row in enumerate(csv.reader(stream, delimiter=delimiter, strict=True), 1):
        for c, value in enumerate(row, 1):
            if value:
                if len(value) > 32767:
                    raise ValueError(f'CSV row {r}, column {c} exceeds the Excel cell limit')
                sheet.cell(r, c, value).data_type = 's'


def read_book(path, data_only=False):
    suffix = Path(path).suffix.lower()
    try:
        if suffix in ('.xlsx', '.xlsm'):
            return load_workbook(path, data_only=data_only, keep_links=False)
        book = Workbook()
        book.remove(book.active)
        if suffix == '.csv':
            read_csv_sheet(Path(path), book.create_sheet('Input'))
        elif suffix == '.xls':
            import xlrd
            source = xlrd.open_workbook(path, formatting_info=True)
            try:
                for table in source.sheets():
                    sheet = book.create_sheet(table.name)
                    for r in range(table.nrows):
                        for c in range(table.ncols):
                            cell = table.cell(r, c)
                            value = cell.value
                            if cell.ctype == xlrd.XL_CELL_DATE:
                                value = xlrd.xldate.xldate_as_datetime(value, source.datemode)
                            target = sheet.cell(r+1, c+1, value)
                            if cell.ctype == xlrd.XL_CELL_TEXT:
                                target.data_type = 's'
                            elif cell.ctype == xlrd.XL_CELL_ERROR:
                                target.value = '#VALUE!'
                                target.data_type = 'e'
                            target.number_format = source.format_map[source.xf_list[cell.xf_index].format_key].format_str
            finally:
                source.release_resources()
        elif suffix == '.xlsb':
            from python_calamine import CalamineWorkbook
            with CalamineWorkbook.from_path(str(path)) as source:
                for name in source.sheet_names:
                    sheet = book.create_sheet(name)
                    for r, row in enumerate(source.get_sheet_by_name(name).to_python(skip_empty_area=False), 1):
                        for c, value in enumerate(row, 1):
                            target = sheet.cell(r, c, value)
                            if isinstance(value, str):
                                target.data_type = 's'
        else:
            raise ValueError('Supported formats: .xlsx, .xlsm, .xls, .xlsb, .csv')
        return book
    except Exception as error:
        raise SourceError(f'Cannot read {Path(path).name}: encrypted, corrupt, unsupported or unreadable workbook. {error}') from error
