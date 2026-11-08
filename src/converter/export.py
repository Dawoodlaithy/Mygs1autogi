from copy import copy
from datetime import datetime
from pathlib import Path
import os
import re
import tempfile
import errno
import shutil
import json

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .config import GI_COLUMNS, CACHE_DIR
from .text import header_key
from .paths import filename_component
from .issues import GTIN, ENGLISH, ARABIC


def verify_values(path, expected_rows, start, width, check_gtin=True):
    """Compare saved mapped values, including literal text GTINs, not just counts."""
    from datetime import date, datetime
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        if book._external_links:
            raise ValueError(f"Unexpected external workbook links in {path}")
        rows = list(book.active.iter_rows(min_row=start, max_col=width))
        if len(rows) != len(expected_rows):
            raise ValueError(f"Saved mapped row count differs in {path}")
        for actual, expected in zip(rows, expected_rows):
            for cell, value in zip(actual, expected):
                saved = cell.value
                if isinstance(value, date) and not isinstance(value, datetime) and isinstance(saved, datetime):
                    saved = saved.date()
                if saved != value and not (saved is None and value == ""):
                    raise ValueError(f"Saved mapped value differs at {path}!{cell.coordinate}")
            gtin_cell = actual[0 if width == 24 else 1]
            if check_gtin and gtin_cell.value is not None and gtin_cell.data_type != "s":
                raise ValueError(f"GTIN is not text at {path}!{gtin_cell.coordinate}")
    finally:
        book.close()


def write_value(cell, value):
    cell.value = value
    # Preserve literal '=' strings without creating Excel formulas.
    if isinstance(value, str):
        cell.data_type = "s"


def publish_output(temporary, path):
    """Publish a verified file without replacing any existing result.

    Temporary files stay in the managed src cache. Same-volume linking gives
    atomic exclusive publication; cross-drive output uses exclusive copying.
    """
    path = Path(path)
    candidate = path
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    collision = 0
    while True:
        try:
            try:
                os.link(temporary, candidate)
            except OSError as error:
                if error.errno != errno.EXDEV and getattr(error, "winerror", None) != 17:
                    raise
                # Output may be on another drive. Exclusive creation still
                # preserves previous results, without staging files in Output.
                with open(candidate, "xb") as destination:
                    try:
                        with open(temporary, "rb") as source:
                            shutil.copyfileobj(source, destination)
                    except Exception:
                        destination.close()
                        candidate.unlink()
                        raise
            return candidate
        except FileExistsError:
            collision += 1
            suffix = f"_{timestamp}" + (f"_{collision}" if collision > 1 else "")
            candidate = path.with_name(f"{path.stem}{suffix}{path.suffix}")


def copy_style(source, target):
    for attr in ("font", "fill", "border", "alignment", "protection"):
        setattr(target, attr, copy(getattr(source, attr)))
    target.number_format = source.number_format


def copy_dimension(source, sheet, index):
    """Re-register dimension styles in the destination workbook as well."""
    target = copy(source)
    target.parent = sheet
    target.index = index
    target._style = None
    copy_style(source, target)
    return target


def sheet_name(issue, used):
    base = re.sub(r"[\x00-\x1f\\/*?:\[\]]", "_", issue).strip("'").strip() or "Issue"
    base = base[:31].rstrip("'") or "Issue"
    candidate, n = base, 2
    while candidate.casefold() in used or candidate.casefold() == "history":
        suffix = f" ({n})"
        candidate = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(candidate.casefold())
    return candidate


def gi_sheet(book, reference):
    sheet = book.active
    sheet.title = "GI_template"
    styles = {}
    if reference is not None and "GI_template" in reference:
        ref = reference["GI_template"]
        for row in ref.iter_rows(max_row=min(ref.max_row, 30)):
            mapped = {header_key(c.value): c for c in row}
            if all(header_key(k) in mapped for k in GI_COLUMNS):
                styles = mapped
                break
    for col, name in enumerate(GI_COLUMNS, 1):
        cell = sheet.cell(1, col, name)
        original = styles.get(header_key(name))
        if original is not None:
            copy_style(original, cell)
            sheet.column_dimensions[cell.column_letter] = copy_dimension(
                original.parent.column_dimensions[original.column_letter], sheet, cell.column_letter)
            sheet.column_dimensions[cell.column_letter].index = cell.column_letter
            sheet.row_dimensions[1].height = original.parent.row_dimensions[original.row].height
        else:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="24476A")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            sheet.column_dimensions[cell.column_letter].width = max(18, min(32, len(name) + 2))
    if not styles:
        sheet.row_dimensions[1].height = 32
    sheet.freeze_panes = "A2"
    return sheet


def source_sheet(book, name, source, reference=None):
    sheet = book.create_sheet(name)
    layout = source.sheet
    cached_layout = source.values_sheet
    columns = source.columns
    for candidate in (reference, source.book):
        if candidate is not None and "Issues Sheet" in candidate:
            layout = candidate["Issues Sheet"]
            cached_layout = (source.cached["Issues Sheet"] if candidate is source.book else layout)
            columns = list(range(1, 17))
            break
    for out_col, source_col in enumerate(columns, 1):
        letter, original_letter = get_column_letter(out_col), get_column_letter(source_col)
        sheet.column_dimensions[letter] = copy_dimension(layout.column_dimensions[original_letter], sheet, letter)
        sheet.column_dimensions[letter].index = letter
        for row in range(1, source.start):
            original = layout.cell(row, source_col)
            target = sheet.cell(row, out_col)
            copy_style(original, target)
            # Header formulas never propagate broken cross-sheet references.
            value = cached_layout.cell(row, source_col).value if original.data_type == "f" else original.value
            if original.data_type == "e" or (isinstance(value, str) and value.startswith("#REF!")):
                value = None
                source.warnings.append(f"Omitted broken template header at {original.coordinate}.")
            elif original.data_type == "f" and value is None:
                source.warnings.append(f"Template header formula cache unavailable at {original.coordinate}; exported blank.")
            write_value(target, value)
    for row in range(1, source.start):
        sheet.row_dimensions[row] = copy_dimension(layout.row_dimensions[row], sheet, row)
    if columns == list(range(1, 17)):
        for merged in layout.merged_cells.ranges:
            if merged.max_row < source.start and merged.max_col <= 16:
                sheet.merge_cells(str(merged))
    sheet.freeze_panes = f"B{source.start}"
    sheet.sheet_view.rightToLeft = layout.sheet_view.rightToLeft
    return sheet


def add_product(sheet, target_row, product, source, reference=None):
    layout = source.sheet
    style_row = product.row
    columns = source.columns
    for candidate in (reference, source.book):
        if candidate is not None and "Issues Sheet" in candidate:
            layout = candidate["Issues Sheet"]
            style_row = source.start
            columns = list(range(1, 17))
            break
    for col, value in enumerate(product.values, 1):
        cell = sheet.cell(target_row, col)
        copy_style(layout.cell(style_row, columns[col - 1]), cell)
        write_value(cell, value)
        if col in (2, 14):
            cell.number_format = "@"
    sheet.row_dimensions[target_row].height = layout.row_dimensions[style_row].height


def export(path, source, gi_rows, issues, reviews, reference=None, *, ticket_id, generated, row_issues, sizes, mapping_reviews=None):
    """Write GI-only output and one workbook per issue, never an empty GI file."""
    gi_path, issue_files = None, {}
    if gi_rows:
        book = Workbook()
        gi = gi_sheet(book, reference if reference is not None else source.book)
        for row_num, values in enumerate(gi_rows, 2):
            for col, value in enumerate(values, 1):
                cell = gi.cell(row_num, col)
                write_value(cell, value)
                cell.number_format = "dd/mm/yyyy" if GI_COLUMNS[col - 1] == "active_from" else "@"
        gi.auto_filter.ref = f"A1:X{len(gi_rows) + 1}"
        gi_path = save_verified(book, path, gi_count=len(gi_rows))
        verify_values(gi_path, gi_rows, 2, 24)
    for issue, products in issues.items():
        if getattr(source, 'flexible', False):
            issue_files[issue] = flexible_issue(path, source, issue, products, reviews, ticket_id, row_issues, mapping_reviews)
            continue
        book = Workbook()
        book.remove(book.active)
        sheet = source_sheet(book, sheet_name(issue, set()), source, reference)
        labels = ["Source Row", "Detected Issues", "Generated English Name", "Generated Arabic Name",
                  "Duplicate Group Size", "Source File", "Ticket ID", "GTIN Group Size",
                  "English Name Group Size", "Arabic Name Group Size"]
        if issue == "GPC Review":
            labels += ["Review reason"] + [f"Unconfirmed suggestion {i} {field}"
                       for i in range(1, 4) for field in ("BrickTitle", "BrickCode", "score")]
            labels += ["Source Worksheet", "Field", "Original Value", "Best Score", "Runner-up Score"]
        if issue == "Mapping Review":
            labels += ["Source Worksheet", "Field", "Original Value", "Suggested Reference Value", "Best Score", "Runner-up Score", "Review Reason"]
        for col, label in enumerate(labels, 17):
            cell = sheet.cell(source.start - 1, col)
            write_value(cell, label)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(wrap_text=True)
            sheet.column_dimensions[cell.column_letter].width = 35
        expected_with_diagnostics = []
        for row, product in enumerate(products, source.start):
            add_product(sheet, row, product, source, reference)
            identity = (str(source.path.resolve()), product.row)
            group_sizes = sizes[product.row]
            group_size = group_sizes.get(issue, "")
            if not group_size and group_sizes:
                group_size = "; ".join(f"{name}: {count}" for name, count in group_sizes.items())
            diagnostics = [product.row, "; ".join(row_issues[identity]), generated[product.row][5],
                           generated[product.row][6], group_size, identity[0], ticket_id,
                           group_sizes.get(GTIN, ""), group_sizes.get(ENGLISH, ""), group_sizes.get(ARABIC, "")]
            if issue == "GPC Review":
                match = reviews.get(product.row)
                diagnostics.append(match.reason if match else "Existing source issue: GPC Review")
                if match:
                    for suggestion in match.suggestions:
                        diagnostics.extend([suggestion.title, suggestion.code, round(suggestion.score, 2)])
                diagnostics.extend([None] * (20 - len(diagnostics)))
                suggestions = match.suggestions if match else ()
                diagnostics += [source.sheet.title, "GPC", product.values[12], suggestions[0].score if suggestions else 0,
                                suggestions[1].score if len(suggestions)>1 else 0]
            if issue == "Mapping Review":
                detail = mapping_reviews[product.row]
                diagnostics += [source.sheet.title, 'Reference values', '', '', '', '', json.dumps(detail,ensure_ascii=False,default=str)]
            mapping_data = [r for r in getattr(source,'value_audit',[]) if r['row'] == product.row]
            if mapping_data:
                diagnostics.append(json.dumps(mapping_data,ensure_ascii=False,default=str))
            expected_with_diagnostics.append(product.values+diagnostics)
            for col, value in enumerate(diagnostics, 17):
                write_value(sheet.cell(row, col), value)
            sheet.cell(row, 23).number_format = "@"
        if getattr(source,'value_audit',None):
            write_value(sheet.cell(source.start-1,17+len(labels)), 'Reference Mapping Diagnostics')
        filename = f"{filename_component(issue)}_{len(products)}_{filename_component(ticket_id, 'Ticket', 40)}.xlsx"
        issue_files[issue] = save_verified(book, Path(path).parent / filename,
                                            issue_count=len(products), source_start=source.start)
        verify_values(issue_files[issue], [p.values for p in products], source.start, 16)
        verify_values(issue_files[issue],expected_with_diagnostics,source.start,len(expected_with_diagnostics[0]),check_gtin=False)
    return gi_path, issue_files


def flexible_issue(path, source, issue, products, reviews, ticket_id, row_issues, mapping_reviews):
    """Preserve arbitrary source columns and cached values, including unmapped data."""
    book = Workbook()
    sheet = book.active
    sheet.title = sheet_name(issue, set())
    for col in range(1, source.width+1):
        letter = get_column_letter(col)
        sheet.column_dimensions[letter] = copy_dimension(source.sheet.column_dimensions[letter], sheet, letter)
        for row in range(1, source.start):
            cell = source.sheet.cell(row,col)
            target = sheet.cell(row,col)
            copy_style(cell,target)
            write_value(target, source.values_sheet.cell(row,col).value if cell.data_type == 'f' else cell.value)
    for merged in source.sheet.merged_cells.ranges:
        if merged.max_row < source.start:
            sheet.merge_cells(str(merged))
    for row in range(1,source.start):
        sheet.row_dimensions[row] = copy_dimension(source.sheet.row_dimensions[row], sheet, row)
    labels = ['Source Worksheet', 'Source Row', 'Detected Issues', 'Source File', 'Ticket ID', 'Review Details', 'Reference Mapping Diagnostics']
    for col,label in enumerate(labels,source.width+1):
        write_value(sheet.cell(source.header_row,col),label)
        sheet.cell(source.header_row,col).font = Font(bold=True)
        sheet.column_dimensions[get_column_letter(col)].width = 32
    expected = []
    for row,product in enumerate(products,source.start):
        sheet.row_dimensions[row].height = source.sheet.row_dimensions[product.row].height
        raw = source.raw_rows[product.row]
        for col,value in enumerate(raw,1):
            target = sheet.cell(row,col)
            copy_style(source.sheet.cell(product.row,col),target)
            write_value(target,value)
        detail = ''
        if issue == 'GPC Review' and product.row in reviews:
            match = reviews[product.row]
            detail = match.reason + '; ' + '; '.join(f'Unconfirmed: {s.title} / {s.code} / {s.score:.2f}' for s in match.suggestions)
        if issue == 'Mapping Review' and product.row in (mapping_reviews or {}):
            detail = str(mapping_reviews[product.row])
        diagnostics = [source.sheet.title, product.row, '; '.join(row_issues[(str(source.path.resolve()),product.row)]),
                       str(source.path.resolve()),ticket_id,detail,
                       json.dumps([r for r in getattr(source,'value_audit',[]) if r['row'] == product.row],ensure_ascii=False,default=str)]
        for col,value in enumerate(diagnostics,source.width+1):
            write_value(sheet.cell(row,col),value)
        expected.append(raw+diagnostics)
    sheet.freeze_panes = f'A{source.start}'
    filename = f"{filename_component(issue)}_{len(products)}_{filename_component(ticket_id, 'Ticket', 40)}.xlsx"
    saved = save_verified(book, Path(path).parent / filename, issue_count=len(products), source_start=source.start)
    verify_values(saved, expected, source.start, source.width+len(labels), check_gtin=False)
    return saved


def save_verified(book, path, *, gi_count=None, issue_count=None, source_start=None):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary_dir = CACHE_DIR / "tmp"
    temporary_dir.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(suffix=".xlsx", dir=temporary_dir)
    os.close(handle)
    try:
        book.save(temporary)
        verify(temporary, gi_count, issue_count, source_start)
        return publish_output(temporary, path)
    finally:
        book.close()
        if os.path.exists(temporary):
            os.unlink(temporary)


def verify(path, count=None, issue_count=None, source_start=None):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        if len(book.sheetnames) != 1:
            raise ValueError("Each exported workbook must contain exactly one worksheet.")
        if count is not None:
            gi = book["GI_template"]
            if list(next(gi.values)) != GI_COLUMNS or gi.max_row != count + 1:
                raise ValueError("Export schema/count verification failed.")
        if issue_count is not None and book.active.max_row != source_start + issue_count - 1:
            raise ValueError("Issue export row-count verification failed.")
        for sheet in book:
            for row in sheet:
                for cell in row:
                    if cell.data_type in ("f", "e") or (isinstance(cell.value, str) and "#REF!" in cell.value):
                        raise ValueError(f"Export contains formula/error at {sheet.title}!{cell.coordinate}.")
    finally:
        book.close()
