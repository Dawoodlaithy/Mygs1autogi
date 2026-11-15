"""Pharma validation and independent upload/GI export routes."""
from collections import Counter
from copy import copy
from datetime import date, datetime
import json
import re
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.cell_range import CellRange
from .config import GI_COLUMNS
from .conversion import Result, assemble
from .dropdowns import References, upload_gpc_representation
from .export import write_value
from .flexible import FlexibleSource
from .issues import duplicate_groups, source_issues
from .modes import pharma
from .modes.general import template_book, blank
from .paths import create_run_folder, filename_component, require_ticket
from .text import text, normalize


def validation_errors(row):
    """Rules explicitly supported by the inspected Pharma field instructions."""
    found=[]
    if text(row[1]) and not re.fullmatch('[0-9]+',text(row[1])):found.append('Invalid Barcode')
    if text(row[9]) and not re.fullmatch(r'[0-9]+(?:[.,][0-9]+)?',text(row[9])):found.append('Invalid Net Content')
    if text(row[16]) and (len(text(row[16]))>50 or re.search(r'\s',text(row[16]))):found.append('Invalid Drug Registration Number')
    if text(row[2]) and text(row[2]) not in ('GTIN','GLN'):found.append('Invalid Type')
    if text(row[15]) and text(row[15]) not in ('active','inactive'):found.append('Invalid Product Status')
    if text(row[17]) and not isinstance(row[17],(date,datetime)):
        try:datetime.strptime(text(row[17]),'%d/%m/%Y')
        except ValueError:found.append('Invalid Drug Registration Date')
    for index,limit in ((3,300),(4,300),(20,3000),(21,3000)):
        if len(text(row[index]))>limit:found.append('Invalid '+pharma.HEADERS[index])
    return found


def save_rows(path, headers, rows, title='Issues'):
    book=Workbook(); sheet=book.active; sheet.title=title
    for r, values in enumerate([headers, *rows],1):
        for c,v in enumerate(values,1):
            write_value(sheet.cell(r,c),v)
            if r > 1 and headers[c-1] == 'Drug Registration Date':
                pharma.format_registration_date(sheet.cell(r,c))
    book.save(path); book.close()


def verify(path, sheet, start, expected):
    book=load_workbook(path,read_only=True)
    try:
        actual=list(book[sheet].iter_rows(min_row=start,values_only=True))
        actual=[row for row in actual if any(v is not None for v in row)]
        if len(actual)!=len(expected):
            raise ValueError(f'Pharma saved row count differs: {path}')
        for row,wanted in zip(actual,expected):
            for a,b in zip(row,wanted):
                if a!=b and not (a is None and b=='') and not (hasattr(a,'date') and a.date()==b):
                    raise ValueError(f'Pharma saved product value differs: {path}')
    finally:
        book.close()


def convert(path, options, template):
    require_ticket(options.ticket_id)
    reason=pharma.configuration_reason(template,options.pharma_output)
    if reason: raise ValueError(reason)
    path=Path(path)
    if not path.is_file():
        raise ValueError(f'Input workbook no longer exists: {path}. Replace or remove this attachment.')
    sheet_name,mandatory=pharma.inspect_template(template)
    company=path.stem if re.fullmatch('[0-9]+',path.stem) else options.company_id
    if options.pharma_output=='gi' and not re.fullmatch('[0-9]+',company or ''):
        raise ValueError(f'{path.name}: enter an explicit numeric Company ID for GI output; Ticket ID is not Company ID.')
    reference=template_book(template)
    try:
        refs=References(reference,unit_minimum=options.unit_minimum if options.unit_minimum is not None else 90,unit_lead=options.unit_lead,
                        country_minimum=options.country_minimum,country_lead=options.country_lead,
                        gpc_minimum=options.minimum_score,gpc_lead=options.minimum_lead)
        representation=upload_gpc_representation(reference,refs,sheet_name,13)
        dosage_values={}
        if 'Source table' in reference:
            table=reference['Source table']
            dosage_values={text(table.cell(2,c).value):{text(table.cell(r,c).value) for r in range(3,table.max_row+1) if not blank(table.cell(r,c).value)} for c in range(1,table.max_column+1) if not blank(table.cell(2,c).value)}
    finally: reference.close()
    selected_profile=(options.pharma_profiles or {}).get(str(path.resolve()),options.mapping_profile)
    if selected_profile and not isinstance(selected_profile,dict):
        selected_profile=json.loads(Path(selected_profile).read_text(encoding='utf-8'))
    source=FlexibleSource(path,options.data_start_row,options.header_minimum,options.header_lead,
                          options.sheet_name,selected_profile,options.sheet_selector,options.mapping_selector,allow_empty=True)
    try:
        extra={}
        for field in pharma.EXTRA:
            configured=(selected_profile or {}).get('pharma_columns',{})
            if field in configured:
                column=configured[field]
                if column is not None and (type(column) is not int or not 1<=column<=source.width):
                    raise ValueError(f'Invalid confirmed Pharma column for {field}.')
                extra[field]=column
                continue
            columns=[c.column for c in source.sheet[source.header_row] if text(c.value).casefold()==field.casefold()]
            if len(columns)>1: raise ValueError(f'Confirm Pharma field mapping: multiple source columns for {field}.')
            extra[field]=columns[0] if columns else None
        assigned=[c for c in extra.values() if c]+[c for c in source.columns if c]
        if len(assigned)!=len(set(assigned)):
            raise ValueError('Confirm Pharma mapping: each source column can supply only one output field.')
        missing=[pharma.HEADERS[c-1] for c in mandatory if (c<=16 and not source.columns[c-1]) or (c>16 and not extra[pharma.HEADERS[c-1]])]
        if missing:
            raise ValueError('Confirm Pharma field mapping: missing required source columns: '+', '.join(missing)+'. Use exact Pharma headers for additional drug fields; canonical fields support --mapping-profile.')
        records={};generated={};audit=[];issues={}
        for p in source.products:
            values,unit,gpc,diagnostics=refs.resolve(p.values,source.sheet.title,p.row,upload=True,gpc_representation=representation)
            audit.extend(diagnostics)
            row=list(values)+[source.value(p.row,extra[f]) if extra[f] else None for f in pharma.EXTRA]
            records[p.row]=row
            found=list(source_issues(p.values[0],options.exception))
            found += ['Missing '+pharma.HEADERS[c-1] for c in mandatory if blank(row[c-1])]
            found += ['GPC Review' if d['field']=='GPC' else 'Mapping Review' for d in diagnostics if d['status']=='review']
            if p.row in source.quantity_reviews: found.append('Mapping Review')
            if text(row[1]) and not re.fullmatch('[0-9]+',text(row[1])): found.append('Invalid Barcode')
            if text(row[9]) and not re.fullmatch(r'[0-9]+(?:[.,][0-9]+)?',text(row[9])): found.append('Invalid Net Content')
            if text(row[16]) and (len(text(row[16]))>50 or re.search(r'\s',text(row[16]))): found.append('Invalid Drug Registration Number')
            if text(row[2]) and text(row[2]) not in ('GTIN','GLN'): found.append('Invalid Type')
            if text(row[15]) and text(row[15]) not in ('active','inactive'): found.append('Invalid Product Status')
            if text(row[17]) and not isinstance(row[17],(date,datetime)):
                try: datetime.strptime(text(row[17]),'%d/%m/%Y')
                except ValueError: found.append('Invalid Drug Registration Date')
            if dosage_values:
                if text(row[18]) and text(row[18]) not in dosage_values: found.append('Product Type Review')
                if text(row[19]) and text(row[19]) not in dosage_values.get(text(row[18]),set()): found.append('Dosage Form Review')
            for index,limit in ((3,300),(4,300),(20,3000),(21,3000)):
                if len(text(row[index]))>limit: found.append('Invalid '+pharma.HEADERS[index])
            generated[p.row]=assemble(values,company,gpc.code or '',options.processing_date or date.today(),{normalize(unit.english):unit.arabic} if unit.english else {},set(),'pharma',True)
            issues[p.row]=list(dict.fromkeys(found))
        if not options.exception:
            comparison={row:list(values) for row,values in generated.items()}
            for p in source.products:
                # Quantity and translated units alone are not a product description.
                if not any(text(records[p.row][i]) for i in (3,5,7)): comparison[p.row][5]=''
                if not any(text(records[p.row][i]) for i in (4,6,8)): comparison[p.row][6]=''
            for row,groups in duplicate_groups(source.products,comparison).items(): issues[row].extend(groups)
        issues={row:list(dict.fromkeys(found)) for row,found in issues.items()}
        ready=[p for p in source.products if not issues[p.row]]
        rejected=[p for p in source.products if issues[p.row]]
        run=create_run_folder(options.output_dir,options.ticket_id,path.stem)
        ticket=filename_component(options.ticket_id); output=None
        if ready:
            output=run/f'Pharma_{options.pharma_output}_Ready_{len(ready)}_{ticket}.xlsx'
            if options.pharma_output=='upload':
                book=template_book(template);sheet=book[sheet_name]
                styles=[copy(sheet.cell(6,c)._style) for c in range(1,23)]
                for cells in sheet.iter_rows(min_row=6):
                    for cell in cells: cell.value=None
                expected=[records[p.row] for p in ready]
                for target,row in enumerate(expected,6):
                    for col,value in enumerate(row,1):
                        cell=sheet.cell(target,col);cell._style=copy(styles[col-1]);write_value(cell,value)
                        if col == 18:
                            pharma.format_registration_date(cell)
                            row[col-1] = cell.value
                for validation in sheet.data_validations.dataValidation:
                    for area in list(validation.sqref.ranges):
                        if area.max_row>=6 and area.max_row<len(ready)+5:
                            validation.sqref.remove(area);extension=CellRange(str(area));extension.max_row=len(ready)+5;validation.add(str(extension))
                book.save(output);book.close();verify(output,sheet_name,6,expected)
            else:
                expected=[generated[p.row] for p in ready]
                save_rows(output,GI_COLUMNS,expected,'GI_template');verify(output,'GI_template',2,expected)
        files={};counts={}
        headers=[text(source.sheet.cell(source.header_row,c).value) for c in range(1,source.width+1)]
        for issue in sorted({i for row in issues.values() for i in row}):
            affected=[p for p in source.products if issue in issues[p.row]]
            target=run/f'{filename_component(issue)}_{len(affected)}_{ticket}.xlsx'
            rows=[source.raw_rows[p.row]+[p.row,'; '.join(issues[p.row])+'; '+json.dumps([a for a in audit if a['row']==p.row and a['status']=='review'],ensure_ascii=False,default=str)] for p in affected]
            save_rows(target,headers+['Source Row','Issue Details'],rows);verify(target,'Issues',2,rows)
            files[issue]=target;counts[issue]=len(affected)
        trace=dict(workflow='Pharma',output_format=pharma.FORMATS[options.pharma_output],selected_sheet=source.sheet.title,header_row=source.header_row,first_product_row=source.start,reference=str(template),mapping=source.mapping_details)
        audit_path=run/'pharma_audit.json'
        audit_path.write_text(json.dumps(dict(trace=trace,reference_mapping=audit,row_issues=issues),ensure_ascii=False,default=str,indent=2),encoding='utf-8')
        assert len(source.products)==len(ready)+len(rejected)
        return Result(len(source.products),len(ready),dict(Counter(i for row in issues.values() for i in row)),sum('GPC Review' in i for i in issues.values()),{},{},[],output,ticket_id=options.ticket_id,rejected_count=len(rejected),issue_files=files,run_dir=run,row_issues=issues,exception=options.exception,source_trace=trace,category_counts=counts,audit_path=audit_path)
    finally: source.close()
