"""Barcode-free upload adapters sharing validation and reference resolution."""
from dataclasses import dataclass
from collections import Counter
from copy import copy
from pathlib import Path
import hashlib
import json
from openpyxl import load_workbook
from openpyxl.worksheet.cell_range import CellRange
from ..config import SOURCE_HEADERS
from ..mapping import detect, data_start, normalized
from ..flexible import FlexibleSource, SheetChoice
from ..source import Product
from ..dropdowns import References, upload_gpc_representation
from ..paths import create_run_folder, filename_component, require_ticket
from ..export import write_value
from . import general, md_general

LABEL = 'Import'
DESCRIPTION = 'Import products without Barcode/GTIN using the selected General or MD template.'
ENABLED = True
TEMPLATES = ()
AmbiguousSheetError = SheetChoice
EXCEPTION_ERROR = 'Import MD does not support --exception: duplicate product descriptions must always be rejected.'
FILENAMES = {'general':'Import General.xlsx','md':'Import MD.xlsx'}


def label(import_type):
    if import_type not in FILENAMES:
        raise ValueError('Import requires a template selection: General or MD (--import-type general|md).')
    return 'Import — ' + ('General' if import_type=='general' else 'MD')


@dataclass
class Layout:
    sheet: str
    header: int
    start: int
    columns: dict
    width: int
    issues_column: int


def inspect_template(book):
    if 'Barcodes' not in book:
        raise ValueError('Configured Import template is missing Barcodes.')
    sheet = book['Barcodes']
    mapping = detect(sheet,range(2,15))
    if 1 in mapping.columns or any(normalized(c.value) in {'gtin','ean','barcode'} for c in sheet[mapping.row]):
        raise ValueError('Import output template must not contain a Barcode/GTIN column.')
    issues = [c.column for c in sheet[mapping.row] if normalized(c.value)=='issues']
    if len(issues)>1:
        raise ValueError('Import template has ambiguous Issues columns.')
    columns = {i:c for i,c in mapping.columns.items() if i in range(2,15)}
    known = set(columns.values()) | {1} | set(issues)
    if any(c.value is not None and c.column not in known for c in sheet[mapping.row]):
        raise ValueError('Import template has unconfigured product fields; update its explicit mapping.')
    start = data_start(sheet,mapping)
    if mapping.row!=1 or start!=6 or normalized(sheet.cell(5,1).value)!='examples':
        raise ValueError('Import template metadata differs from the inspected header/example layout; update configuration.')
    for name in general.LOOKUPS:
        if name not in book:
            raise ValueError(f'Import template missing lookup sheet {name}.')
    return Layout(sheet.title,mapping.row,start,columns,sheet.max_column,issues[0] if issues else sheet.max_column+1)


def export(template,path,products,layout,source,issues=None,audit=None):
    book=general.template_book(template)
    sheet=book[layout.sheet]
    expected=[]
    try:
        styles={col:copy(sheet.cell(layout.start,col)._style) for col in range(1,layout.width+1)}
        for cells in sheet.iter_rows(min_row=layout.start):
            for cell in cells:
                cell.value=None
                cell.comment=None
                cell.hyperlink=None
        if issues is not None:
            write_value(sheet.cell(layout.header,layout.issues_column),'Issues')
            sheet.column_dimensions[sheet.cell(1,layout.issues_column).column_letter].width=65
        for target,p in enumerate(products,layout.start):
            for field,col in layout.columns.items():
                cell=sheet.cell(target,col)
                if not cell.has_style: cell._style=copy(styles[col])
                write_value(cell,p.values[field])
            if issues is not None:
                reasons=list(issues[p.row])
                failures=[r for r in (audit or []) if r['row']==p.row and r['status']=='review']
                reasons += [f"{r['field']}: {r['reason']}; suggestions: {json.dumps(r['suggestions'],ensure_ascii=False)}" for r in failures]
                reasons += [f'Source: {source.sheet.title}, row {p.row}']
                write_value(sheet.cell(target,layout.issues_column),'; '.join(reasons))
            expected.append([sheet.cell(target,col).value for col in range(1,sheet.max_column+1)])
        for validation in sheet.data_validations.dataValidation:
            for area in list(validation.sqref.ranges):
                if area.max_row>=layout.start and area.max_row<len(products)+layout.start-1:
                    validation.sqref.remove(area)
                    extension=CellRange(str(area));extension.max_row=len(products)+layout.start-1
                    validation.add(str(extension))
        book.save(path)
        expected_sheets=book.sheetnames
    finally:
        book.close()
    saved=load_workbook(path,read_only=True,data_only=False)
    try:
        if saved.sheetnames!=expected_sheets or saved._external_links:
            raise ValueError('Import export worksheet/link verification failed.')
        sheet=saved[layout.sheet]
        rows=[r for r in sheet.iter_rows(min_row=layout.start,values_only=True) if any(not general.blank(v) for v in r)]
        if len(rows)!=len(products):
            raise ValueError('Import saved product count mismatch.')
        for actual,values in zip(rows,expected):
            if any(a!=v and not (a is None and v=='') for a,v in zip(actual,values)):
                raise ValueError('Import saved product/issue values differ.')
        for tab in saved:
            for row in tab:
                if any(c.data_type=='e' or c.data_type=='f' and ('#REF!' in c.value or '[' in c.value) for c in row):
                    raise ValueError('Import output contains an Excel error or broken external reference.')
        return dict(path=str(Path(path).resolve()),count=len(rows),verified=True,source_rows=[p.row for p in products])
    finally:
        saved.close()


def convert(path,output_root,template,ticket_id,exception=False,sheet_name=None,data_start_row=None,*,
            import_type=None,header_minimum=95,header_lead=5,value_references=None,gpc_representation=None,
            sheet_selector=None,mapping_selector=None,mapping_profile=None):
    from ..conversion import Result
    workflow=label(import_type)
    require_ticket(ticket_id)
    if import_type=='md' and exception: raise ValueError(EXCEPTION_ERROR)
    if template is None or not Path(template).is_file():
        raise ValueError(f'{FILENAMES[import_type]} is missing; configure the selected Import reference explicitly.')
    ref=general.template_book(template)
    try:
        layout=inspect_template(ref)
        refs=value_references or References(ref)
        refs.provenance['configured_reference']=str(Path(template).resolve())
        representation=gpc_representation or upload_gpc_representation(ref,refs,layout.sheet,layout.columns[12])
    finally: ref.close()
    path=Path(path).resolve()
    before=hashlib.sha256(path.read_bytes()).hexdigest()
    source=FlexibleSource(path,data_start_row,header_minimum,header_lead,sheet_name,mapping_profile,sheet_selector,mapping_selector,import_mode=True)
    try:
        originals={p.row:Product(p.row,list(p.values)) for p in source.products}
        products=[];audit=[]
        for p in source.products:
            values,_,_,records=refs.resolve(p.values,source.sheet.title,p.row,upload=True,gpc_representation=representation)
            products.append(Product(p.row,values));audit.extend(records)
        required=general.REQUIRED if import_type=='general' else md_general.REQUIRED
        issues=general.validate(products,source.sheet,exception,required=required,check_gtin=False)
        for record in audit:
            if record['status']=='review':
                category='GPC Review' if record['field']=='GPC' else 'Mapping Review'
                if category not in issues[record['row']]: issues[record['row']].append(category)
        ready=[p for p in products if not issues[p.row]]
        rejected=[p for p in products if issues[p.row]]
        if len(products)!=len(ready)+len(rejected): raise ValueError('Import reconciliation failed.')
        run_dir=create_run_folder(output_root,ticket_id,path.stem)
        output=None;exports={};files={};counts={}
        if ready:
            output=run_dir/f"Import_{'General' if import_type=='general' else 'MD'}_Ready_{len(ready)}_{filename_component(ticket_id)}.xlsx"
            exports['Ready']=export(template,output,ready,layout,source)
        categories={k:v for k,v in general.CATEGORIES.items() if k!='Duplicate GTINs'}
        categories.update({'Mapping Review':{'Mapping Review'},'GPC Review':{'GPC Review'}})
        for category,messages in categories.items():
            selected=[originals[p.row] for p in rejected if messages.intersection(issues[p.row])]
            counts[category]=len(selected)
            if selected:
                file=run_dir/f'{category}_{len(selected)}_{filename_component(ticket_id)}.xlsx'
                details={p.row:[v for v in issues[p.row] if v in messages] for p in selected}
                exports[category]=export(template,file,selected,layout,source,details,audit)
                files[category]=file
        if {r for k,v in exports.items() if k!='Ready' for r in v['source_rows']}!={p.row for p in rejected}:
            raise ValueError('Import rejected rows are not covered by saved issue files.')
        if hashlib.sha256(path.read_bytes()).hexdigest()!=before: raise ValueError('Source changed during import.')
        trace=dict(workflow=workflow,import_type=import_type,input_path=str(path),worksheets=source.book.sheetnames,
                   selected_sheet=source.sheet.title,header_row=source.header_row,first_product_row=source.start,
                   field_mapping=source.mapping_details,source_rows=[p.row for p in products],
                   record_identities=[[str(path),source.sheet.title,p.row] for p in products],
                   original_source_headers=[source.sheet.cell(source.header_row,c).value for c in range(1,source.width+1)],
                   original_source_values=source.raw_rows,reference_value_mappings=audit,reference_columns=refs.provenance,
                   source_barcode_values={p.row:p.values[1] for p in originals.values()} if source.columns[1] else {},
                   template=str(Path(template).resolve()),template_mapping={SOURCE_HEADERS[f]:c for f,c in layout.columns.items()},
                   template_first_product_row=layout.start,gpc_representation=representation,
                   ready_source_rows=[p.row for p in ready],rejected_source_rows=[p.row for p in rejected],exports=exports,
                   mapping_counts=dict(Counter(r['method'] if r['status']=='accepted' else 'Unresolved' for r in audit if r['status']!='blank')),
                   source_sha256=before,source_unchanged=True)
        audit_path=run_dir/'Import_audit.json';audit_path.write_text(json.dumps(trace,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
        return Result(len(products),len(ready),dict(Counter(v for p in rejected for v in issues[p.row])),counts['GPC Review'],{}, {},source.warnings,output,
                      ticket_id=ticket_id,rejected_count=len(rejected),issue_files=files,run_dir=run_dir,row_issues=issues,
                      exception=exception,source_trace=trace,category_counts=counts,audit_path=audit_path)
    finally: source.close()
