"""MD upload workflow, explicitly mapped to the inspected MD reference layout."""
from pathlib import Path

from . import general
from ..config import SOURCE_HEADERS
from ..text import header_key
from ..references import WORKFLOWS

LABEL = "MD General"
DESCRIPTION = "MD General — Validate and export using the MD upload template."
TEMPLATES = ("MD General Sheet.xlsx",)
REQUIRED = (3, 5, 9, 10)
EXCEPTION_HELP = "MD General allows blank Arabic fields. Identical GTIN copies appear in the informational workbook."
EXCEPTION_ERROR = "MD General does not support --exception: duplicate product data and GTINs must always be rejected."
AmbiguousSheetError = general.AmbiguousSheetError
# Semantic field names -> one-based columns in the supplied MD template.
# Quantity and unit are shared; there are no separate Arabic quantity/unit fields.
FIELD_MAP = {"Barcode": 2, "Brand Name English": 4, "Brand Name Arabic": 5,
             "Functional Name English": 6, "Functional Name Arabic": 7,
             "Variant English": 8, "Variant Arabic": 9,
             "Net Content": 10, "Unit Of Measures": 11}


def reference_candidates(root):
    folder = Path(root) / "src" / "Reference"
    return [folder / name for name in WORKFLOWS["md_general"].templates if (folder / name).is_file()]


def configuration_message(root):
    found = reference_candidates(root)
    if len(found) > 1:
        return "Multiple MD General upload templates found: " + ", ".join(p.name for p in found) + ". Please select the MD upload template."
    return "MD General Sheet.xlsx was not found in src\\Reference. Please select the MD upload template."


def inspect_template(path):
    """Reject incompatible mappings before applying any product validation.

    The inspected MD specification uses the same field positions as canonical
    MyGS1, but its own example, formatting, validation and lookup content.
    An altered schema needs an explicit mapping, never a GI/MyGS1 fallback.
    """
    book = general.template_book(path)
    try:
        if "Barcodes" not in book:
            raise ValueError("MD General configuration: product sheet Barcodes is missing.")
        sheet = book["Barcodes"]
        actual = {header_key(sheet.cell(1, col).value): col for col in range(1, sheet.max_column + 1)}
        for field, col in FIELD_MAP.items():
            if actual.get(header_key(field)) != col:
                raise ValueError(f"MD General configuration: cannot map {field!r} to the inspected column {col}; update the MD field mapping.")
        if any(header_key(sheet.cell(1, i + 1).value) != header_key(name)
               for i, name in enumerate(SOURCE_HEADERS) if i):
            raise ValueError("MD General configuration: unsupported product column layout; update the MD field mapping.")
        if str(sheet.cell(5, 1).value).strip().casefold() != "examples":
            raise ValueError("MD General configuration: expected the inspected example at row 5; update the first product row mapping.")
        if sheet.max_column > 17 or (sheet.max_column == 17 and header_key(sheet.cell(1, 17).value) != "issues"):
            raise ValueError("MD General configuration: unrecognized additional product columns; update the MD field mapping.")
        for name in general.LOOKUPS:
            if name not in book:
                raise ValueError(f"MD General configuration: missing lookup sheet {name!r}.")
        return {"product_sheet": "Barcodes", "header_row": 1, "first_product_row": 6,
                "fields": FIELD_MAP.copy(), "shared_quantity_and_unit": True}
    finally:
        book.close()


def convert(path, output_root, template, ticket_id, exception=False, sheet_name=None, data_start_row=None,
            *, header_minimum=95, header_lead=5, value_references=None, gpc_representation=None):
    if exception:
        raise ValueError(EXCEPTION_ERROR)
    if template is None or not Path(template).is_file():
        raise ValueError("MD General upload template is missing. Select MD General Sheet.xlsx; GI/MyGS1 templates are not substituted.")
    inspect_template(template)
    return general.convert(path, output_root, template, ticket_id, exception, sheet_name, data_start_row,
                           ready_prefix="MD_General_Ready", workflow=LABEL, required=REQUIRED,
                           header_minimum=header_minimum, header_lead=header_lead,
                           value_references=value_references,gpc_representation=gpc_representation)
