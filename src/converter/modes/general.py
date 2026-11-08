"""MyGS1 validation and template-preserving export; no GI transformations."""
from collections import Counter, defaultdict
from copy import copy
from decimal import Decimal, InvalidOperation
from pathlib import Path
import hashlib
import json
import posixpath
import warnings
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.datavalidation import DataValidation

from ..config import SOURCE_HEADERS
from ..issues import ARABIC, ENGLISH, GTIN, duplicate_groups, name_key
from ..paths import create_run_folder, filename_component, require_ticket
from ..source import Product, SourceError
from ..text import header_key, identifier
from ..mapping import detect, data_start, MappingError
from ..dropdowns import References, upload_gpc_representation

LABEL = "General"
DESCRIPTION = "Validate MyGS1 records into ready products and separate issue workbooks."
ENABLED = True
TEMPLATES = ("Upload Mygs1.xlsx",)
LOOKUPS = ("GPC DropDown Values", "UnitOfMeasure DropDown Values", "countries DeopDownValues")
REQUIRED = (3, 4, 5, 6, 9, 10)
MISSING = {i: "missing " + SOURCE_HEADERS[i] for i in REQUIRED}
MISSING_TEMPLATE = "Upload Mygs1.xlsx was not found in src\\Reference. Please select the template."
CATEGORIES = {"Duplicate Data": {ENGLISH, ARABIC}, "Empty Cells": set(MISSING.values()), "Duplicate GTINs": {GTIN}}


class AmbiguousSheetError(SourceError):
    def __init__(self, candidates, counts=None):
        self.candidates = candidates
        self.counts = counts or {}
        super().__init__("Multiple MyGS1 product sheets: " + ", ".join(candidates)
                         + ". Select a source sheet explicitly (batch: --sheet).")


def blank(value):
    return value is None or isinstance(value, str) and not value.strip()


def product_header(sheet):
    try:
        return detect(sheet, strict=False).row
    except MappingError:
        return None


def select_sheet(book, sheet_name=None):
    candidates = [s.title for s in book if product_header(s) is not None]
    if sheet_name:
        if sheet_name not in candidates:
            raise SourceError(f"Sheet {sheet_name!r} has no identifiable product header mapping.")
        return book[sheet_name]
    if "Barcodes" in candidates:
        return book["Barcodes"]
    if len(candidates) == 1:
        return book[candidates[0]]
    if not candidates:
        raise SourceError("No MyGS1 product sheet found; source header mapping requires review.")
    raise AmbiguousSheetError(candidates)


def first_product_row(sheet, data_start_row=None):
    start = data_start(sheet, detect(sheet, strict=False))
    if data_start_row is not None:
        if data_start_row < start:
            raise SourceError(f"Data start row must be at least {start}, below template/example rows.")
        start = data_start_row
    return start


def read_products(book, cached, sheet_name=None, data_start_row=None, *, required=REQUIRED, header_minimum=95, header_lead=5):
    try:
        sheet = select_sheet(book, sheet_name)
    except AmbiguousSheetError as error:
        for title in error.candidates:
            try:
                error.counts[title] = len(read_products(book, cached, title, data_start_row, required=required,
                                                     header_minimum=header_minimum, header_lead=header_lead)[1])
            except (SourceError, MappingError) as problem:
                error.counts[title] = f"unavailable: {problem}"
        raise
    start = first_product_row(sheet, data_start_row)
    mapping = detect(sheet, (1, *required), header_minimum, header_lead)
    sheet.source_mapping = mapping.details
    sheet.unmapped_headers = [str(sheet.cell(mapping.row, c).value) for c in range(1, sheet.max_column+1)
                              if c not in mapping.columns.values() and sheet.cell(mapping.row, c).value is not None]
    products = []
    for row in range(start, sheet.max_row + 1):
        values = []
        for field in range(16):
            col = mapping.columns.get(field)
            if col is None:
                values.append(None)
                continue
            cell = sheet.cell(row, col)
            value = cell.value
            if cell.data_type == "f":
                stored = cached[sheet.title].cell(row, col)
                value = stored.value
                if value is None and stored.data_type not in {"s", "str", "inlineStr"} and cell.value.strip() != '=\"\"':
                    raise SourceError(f"{sheet.title}!{cell.coordinate}: formula cache unavailable. Recalculate and save in Excel.")
            if cell.data_type == "e" or (cell.data_type == "f" and stored.data_type == "e"):
                raise SourceError(f"{sheet.title}!{cell.coordinate}: source Excel error.")
            values.append(value)
        # Unmapped descriptive columns can still establish a partial product.
        # Generated Issues cells alone are not products.
        extra_data = any(not blank(sheet.cell(row, c).value) for c in range(1, sheet.max_column+1)
                         if c not in mapping.columns.values()
                         and header_key(sheet.cell(mapping.row, c).value) != "issues")
        if all(blank(v) for v in values) and not extra_data:
            continue
        values[1] = identifier(values[1], sheet.cell(row, mapping.columns[1]).number_format)
        products.append(Product(row, values))
    # Q is generated output, never authoritative validation input.
    return sheet, products


def quantity_key(value):
    normalized = name_key(str(value))
    try:
        number = Decimal(normalized)
        if number.is_finite():
            return number
    except InvalidOperation:
        pass
    return normalized


def validate(products, sheet, exception=False, *, required=REQUIRED, check_gtin=True):
    issues = {p.row: [MISSING[i] for i in required if blank(p.values[i])]
              for p in products}
    if exception:
        return issues
    # Reuse the established exact GTIN grouping, without generating GI names.
    if check_gtin:
        generated = {p.row: [identifier(p.values[1], sheet.cell(p.row, 2).number_format), "", "", "", "", "", ""]
                     for p in products}
        for row, found in duplicate_groups(products, generated).items():
            issues[row].extend(found)
    for issue, brand, function, variant, english in ((ENGLISH, 3, 5, 7, True), (ARABIC, 4, 6, 8, False)):
        groups = defaultdict(list)
        for p in products:
            v = p.values
            if any(blank(v[i]) for i in (brand, function, 9, 10)):
                continue
            key = tuple(name_key(str(v[i]) if v[i] is not None else "", english) for i in (brand, function, variant))
            key += (quantity_key(v[9]), name_key(str(v[10]), english))
            groups[key].append(p.row)
        for rows in groups.values():
            if len(rows) > 1:
                for row in rows:
                    issues[row].append(issue)
    return issues


def populate(sheet, products, source_sheet, issues=None):
    styles = [copy(sheet.cell(6, c)._style) for c in range(1, 17)]
    for row in sheet.iter_rows(min_row=6):
        for cell in row:
            cell.value = None
            cell.comment = None
            cell.hyperlink = None
    for target, product in enumerate(products, 6):
        for col, value in enumerate(product.values, 1):
            cell = sheet.cell(target, col)
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"
            if not cell.has_style:
                cell._style = copy(styles[col - 1])
            # GTINs were cleaned as text on input, including numeric display masks.
            if col == 2:
                cell.number_format = "@"
        if issues is not None:
            cell = sheet.cell(target, 17, "; ".join(issues[product.row]))
            cell.data_type = "s"
            cell.alignment = copy(sheet.cell(5, 17).alignment)
    for validation in sheet.data_validations.dataValidation:
        for area in list(validation.sqref.ranges):
            if area.max_row >= 6 and area.max_row < len(products) + 5:
                validation.sqref.remove(area)
                extended = CellRange(str(area))
                extended.max_row = len(products) + 5
                validation.add(str(extended))


def template_book(template):
    """Restore Excel x14 dropdowns as standard validations openpyxl can save."""
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Data Validation extension is not supported and will be removed")
        book = load_workbook(template)
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
          "xm": "http://schemas.microsoft.com/office/excel/2006/main"}
    try:
        with ZipFile(template) as archive:
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            relations = {r.attrib["Id"]: r.attrib["Target"] for r in
                         ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))}
            for node in workbook.findall("s:sheets/s:sheet", ns):
                target = relations[node.attrib[f"{{{ns['r']}}}id"]]
                member = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
                xml = ET.fromstring(archive.read(member))
                for item in xml.findall(".//x14:dataValidation", ns):
                    attrs = {key: value for key, value in item.attrib.items() if key in DataValidation.__attrs__}
                    validation = DataValidation(**attrs)
                    for name in ("formula1", "formula2"):
                        formula = item.find(f"x14:{name}/xm:f", ns)
                        if formula is not None:
                            setattr(validation, name, formula.text)
                    area = item.find("xm:sqref", ns)
                    if area is None or not area.text:
                        raise ValueError("Template dropdown has no cell range.")
                    validation.sqref = area.text
                    book[node.attrib["name"]].add_data_validation(validation)
        return book
    except Exception:
        book.close()
        raise


def verify_export(output, products, issues=None):
    """Verify all saved values in order, never collapse duplicate GTIN rows."""
    saved = load_workbook(output, read_only=True, data_only=False)
    try:
        if saved.sheetnames != ["Barcodes", *LOOKUPS]:
            raise ValueError(f"Unexpected worksheets in saved output: {output}")
        if saved._external_links:
            raise ValueError(f"External workbook links in saved output: {output}")
        for tab in saved:
            for row in tab:
                for cell in row:
                    if cell.data_type == "e" or (cell.data_type == "f" and ("#REF!" in str(cell.value) or "[" in str(cell.value))):
                        raise ValueError(f"Broken formula/external link in {output.name}!{tab.title}!{cell.coordinate}")
        sheet = saved["Barcodes"]
        records = [(row, cells) for row, cells in enumerate(
            sheet.iter_rows(min_row=6, max_col=17 if issues is not None else 16), 6)
            if any(not blank(c.value) for c in cells)]
        if len(records) != len(products):
            raise ValueError(f"Saved row count mismatch in {output}: {len(records)} != {len(products)}")
        for (row, cells), product in zip(records, products):
            for index, (cell, expected) in enumerate(zip(cells[:16], product.values)):
                # Empty strings are stored as empty cells by Excel/openpyxl.
                equal = cell.value == expected or cell.value is None and expected == ""
                if not equal or index == 1 and not blank(expected) and cell.data_type != "s":
                    raise ValueError(f"Saved value mismatch at {output.name}!{cell.coordinate}; source row {product.row}")
            if issues is not None and cells[16].value != "; ".join(issues[product.row]):
                raise ValueError(f"Saved issue mismatch at {output.name}!Q{row}")
        return {"path": str(output.resolve()), "count": len(records), "verified": True,
                "rows": [{"source_row": p.row, "output_row": row} for (row, _), p in zip(records, products)]}
    finally:
        saved.close()


def export(template, output, products, source_sheet, issues=None, mapping_audit=None):
    book = template_book(template)
    try:
        for title in ("Barcodes", *LOOKUPS):
            if title not in book:
                raise ValueError(f"General template missing worksheet: {title}")
        sheet = book["Barcodes"]
        layout = detect(sheet, range(1, 16))
        if any(layout.columns[i] != i+1 for i in range(1, 16)) or sheet.max_column > 17:
            raise ValueError("Upload template configuration differs from its declared A:P output layout; update the reference mapping.")
        for title in list(book.sheetnames):
            if title not in ("Barcodes", *LOOKUPS):
                del book[title]
        if sheet.max_column > 16:
            sheet.delete_cols(17, sheet.max_column - 16)
        if issues is not None:
            for row, value in enumerate(("Issues", "Business-facing issue details", "Combined issues separated by ';'", "Yes", "Example issue summary"), 1):
                sheet.cell(row, 17, value)._style = copy(sheet.cell(row, 16)._style)
            sheet.column_dimensions["Q"].width = 65
        populate(sheet, products, source_sheet, issues)
        if mapping_audit is not None:
            for col,label in enumerate(('Source Worksheet','Source Row','Reference Mapping Diagnostics'),18):
                sheet.cell(1,col,label)
            for row,p in enumerate(products,6):
                sheet.cell(row,18,source_sheet.title)
                sheet.cell(row,19,p.row)
                sheet.cell(row,20,json.dumps([r for r in mapping_audit if r['row']==p.row],ensure_ascii=False,default=str))
        book.save(output)
    finally:
        book.close()
    verified = verify_export(output, products, issues)
    if mapping_audit is not None:
        saved = load_workbook(output,read_only=True)
        try:
            for row,p in enumerate(products,6):
                if saved['Barcodes'].cell(row,18).value != source_sheet.title or saved['Barcodes'].cell(row,19).value != p.row or saved['Barcodes'].cell(row,20).value != json.dumps([r for r in mapping_audit if r['row']==p.row],ensure_ascii=False,default=str):
                    raise ValueError('Saved mapping diagnostics differ from expected source row')
        finally:
            saved.close()
    return verified


def convert(path, output_root, template, ticket_id, exception=False, sheet_name=None, data_start_row=None,
            *, ready_prefix="MyGS1_Ready", workflow="General", required=REQUIRED, header_minimum=95, header_lead=5,
            value_references=None, gpc_representation=None):
    from ..conversion import Result

    require_ticket(ticket_id)
    if template is None or not Path(template).is_file():
        raise ValueError(MISSING_TEMPLATE)
    path = Path(path).resolve()
    if value_references is None or gpc_representation is None:
        lookup_book = template_book(template)
        try:
            value_references = value_references or References(lookup_book)
            value_references.provenance['configured_reference'] = str(Path(template).resolve())
            gpc_representation = gpc_representation or upload_gpc_representation(lookup_book,value_references)
        finally:
            lookup_book.close()
    with path.open("rb") as stream:
        before = hashlib.file_digest(stream, "sha256").hexdigest()
    book = load_workbook(path)
    cached = None
    try:
        cached = load_workbook(path, data_only=True)
        source_sheet, products = read_products(book, cached, sheet_name, data_start_row, required=required,
                                              header_minimum=header_minimum, header_lead=header_lead)
        originals = {p.row: Product(p.row,list(p.values)) for p in products}
        value_audit, mapping_failures = [], {}
        canonical = []
        for p in products:
            values,_,_,records = value_references.resolve(p.values,source_sheet.title,p.row,upload=True,gpc_representation=gpc_representation)
            canonical.append(Product(p.row,values))
            value_audit.extend(records)
            mapping_failures[p.row] = sorted({'GPC Review' if r['field']=='GPC' else 'Mapping Review' for r in records if r['status']=='review'})
        products = canonical
        issues = validate(products, source_sheet, exception, required=required)
        for p in products:
            issues[p.row].extend(mapping_failures[p.row])
        accepted = [p for p in products if not issues[p.row]]
        rejected = [p for p in products if issues[p.row]]
        if len(products) != len(accepted) + len(rejected) or len({p.row for p in products}) != len(products):
            raise ValueError("Source-row reconciliation failed.")
        trace = {"workflow": workflow, "input_path": str(path), "worksheets": book.sheetnames,
                 "field_mapping": source_sheet.source_mapping, "unmapped_headers": source_sheet.unmapped_headers,
                 "selected_sheet": source_sheet.title, "header_row": product_header(source_sheet),
                 "first_product_row": first_product_row(source_sheet, data_start_row),
                 "first_actual_product_row": products[0].row if products else None,
                 "source_rows": [p.row for p in products], "products_read": len(products),
                 "ready": len(accepted), "unique_rejected": len(rejected),
                 "ready_source_rows": [p.row for p in accepted],
                 "rejected_source_rows": [p.row for p in rejected], "exports": {},
                 "reference_value_mappings": value_audit, "reference_columns": value_references.provenance,
                 "gpc_representation": gpc_representation,
                 "mapping_counts": dict(Counter(r['method'] if r['status']=='accepted' else 'Unresolved' for r in value_audit if r['status']!='blank')),
                 "original_values": {p.row: p.values for p in originals.values()},
                 "canonical_values": {p.row: p.values for p in products}}
        run_dir = create_run_folder(output_root, ticket_id, Path(path).stem)
        ticket = filename_component(ticket_id)
        output = None
        if accepted:
            output = run_dir / f"{ready_prefix}_{len(accepted)}_{ticket}.xlsx"
            trace["exports"]["Ready"] = export(template, output, accepted, source_sheet)
        issue_files = {}
        category_counts = {}
        categories = dict(CATEGORIES)
        for category in ('Mapping Review','GPC Review'):
            if any(category in issues[p.row] for p in rejected):
                categories[category] = {category}
        for category, messages in categories.items():
            selected = [p for p in rejected if messages.intersection(issues[p.row])]
            category_counts[category] = len(selected)
            if selected:
                target = run_dir / f"{category}_{len(selected)}_{ticket}.xlsx"
                details = {p.row: [message for message in issues[p.row] if message in messages] for p in selected}
                if category in ('Mapping Review','GPC Review'):
                    for p in selected:
                        details[p.row] += [f"{r['field']}: {r['reason']}" for r in value_audit if r['row']==p.row and r['status']=='review' and (r['field']=='GPC')==(category=='GPC Review')]
                trace["exports"][category] = export(template, target, [originals[p.row] for p in selected], source_sheet, details,
                    mapping_audit=value_audit if category in ('Mapping Review','GPC Review') else None)
                issue_files[category] = target
        exported_rejected = {row["source_row"] for category, entry in trace["exports"].items()
                             if category != "Ready" for row in entry["rows"]}
        if exported_rejected != {p.row for p in rejected}:
            raise ValueError("Saved issue files do not cover every rejected source row.")
        with path.open("rb") as stream:
            after = hashlib.file_digest(stream, "sha256").hexdigest()
        if before != after:
            raise ValueError("Source workbook changed during processing; rerun against a stable source.")
        trace.update(category_counts=category_counts, source_sha256=before, source_unchanged=True)
        audit_path = run_dir / "General_audit.json"
        audit_path.write_text(json.dumps(trace, ensure_ascii=False, indent=2), encoding="utf-8")
        counts = Counter(message for p in rejected for message in issues[p.row])
        return Result(len(products), len(accepted), dict(counts), category_counts.get('GPC Review',0), {}, {}, [], output,
                      ticket_id=ticket_id, rejected_count=len(rejected), run_dir=run_dir, issue_files=issue_files,
                      row_issues={p.row: issues[p.row] for p in rejected}, exception=exception,
                      source_trace=trace, category_counts=category_counts, audit_path=audit_path)
    finally:
        book.close()
        if cached is not None:
            cached.close()
