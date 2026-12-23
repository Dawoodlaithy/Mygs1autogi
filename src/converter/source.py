from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from .text import identifier, text, example_gtin, replace_fractions
from .mapping import detect, data_start, MappingError, metadata_row


def has_formulas(book):
    # Inspect only stored cells; iter_rows can materialize large blank ranges.
    return any(cell.data_type == 'f' for sheet in book for cell in sheet._cells.values())


class SourceError(ValueError):
    pass


@dataclass
class Product:
    row: int
    values: list


class Source:
    def __init__(self, path: Path, data_start_row=None, header_minimum=95, header_lead=5):
        self.path = path
        self.book = load_workbook(path, data_only=False)
        self.cached = load_workbook(path, data_only=True) if has_formulas(self.book) else self.book
        self.warnings = []
        self.header_minimum, self.header_lead = header_minimum, header_lead
        try:
            if "Original Sheet" not in self.book:
                raise SourceError("Missing Original Sheet; Ready Sheet/GI output cannot be used as input.")
            self.sheet = self.book["Original Sheet"]
            self.values_sheet = self.cached["Original Sheet"]
            self.columns, self.header_row = self.detect_header()
            self.start = data_start_row or self.header_row + 1
            if self.start <= self.header_row:
                raise SourceError("Data start row must be below the detected header area.")
            self.products = self.read_products()
        except Exception:
            self.close()
            raise

    def close(self):
        self.book.close()
        if self.cached is not self.book:
            self.cached.close()

    def detect_header(self):
        try:
            mapping = detect(self.sheet, range(16), self.header_minimum, self.header_lead)
            self.mapping_details = mapping.details
            return [mapping.columns[i] for i in range(16)], data_start(self.sheet, mapping)-1
        except MappingError as error:
            raise SourceError(str(error)) from error

    def value(self, row, col):
        raw = self.sheet.cell(row, col)
        cached = self.values_sheet.cell(row, col)
        if raw.data_type == "f" and cached.value is None:
            raise SourceError(f"Original Sheet!{raw.coordinate}: formula cache unavailable. "
                              "Recalculate and save the source in Excel, or provide values.")
        cell = cached if raw.data_type == "f" else raw
        if cell.data_type == "e":
            raise SourceError(f"Original Sheet!{raw.coordinate}: source Excel error {cell.value}.")
        return replace_fractions(cell.value)

    def read_products(self):
        products = []
        unknown_formula_rows = []
        for row in range(self.start, self.sheet.max_row + 1):
            cells = [self.sheet.cell(row, col) for col in self.columns]
            if metadata_row([c.value for c in cells]):
                continue
            actual = any(c.data_type != "f" and text(c.value) for c in cells)
            cached_actual = any(c.data_type == "f" and text(self.values_sheet.cell(row, c.column).value)
                                for c in cells)
            if not actual and not cached_actual:
                if any(c.data_type == "f" and self.values_sheet.cell(row, c.column).value is None for c in cells):
                    unknown_formula_rows.append(row)
                continue
            values = [self.value(row, col) for col in self.columns]
            values[1] = identifier(values[1], cells[1].number_format)
            if example_gtin(values[1]):
                self.warnings.append(f'{self.sheet.title}!{row}: ignored example GTIN 6221234567891.')
                continue
            products.append(Product(row, values))
        if unknown_formula_rows:
            self.warnings.append(
                f"Ignored {len(unknown_formula_rows)} formula-only rows with no actual product data; "
                f"unavailable caches mean their blankness cannot be confirmed (rows "
                f"{', '.join(map(str, unknown_formula_rows[:10]))}).")
        return products
