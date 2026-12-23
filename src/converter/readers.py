"""Read-only input adapters normalized to the shared worksheet interface."""
from pathlib import Path
from openpyxl import Workbook, load_workbook
from .source import SourceError

EXTENSIONS = ('.xlsx', '.xlsm', '.xls', '.xlsb')


def read_book(path, data_only=False):
    suffix = Path(path).suffix.lower()
    try:
        if suffix in ('.xlsx', '.xlsm'):
            return load_workbook(path, data_only=data_only, keep_links=False)
        book = Workbook()
        book.remove(book.active)
        if suffix == '.xls':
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
            raise ValueError('Supported formats: .xlsx, .xlsm, .xls, .xlsb')
        return book
    except Exception as error:
        raise SourceError(f'Cannot read {Path(path).name}: encrypted, corrupt, unsupported or unreadable workbook. {error}') from error
