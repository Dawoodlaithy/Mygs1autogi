"""Read once, route by GTIN, validate by family and destination, reconcile every row."""
from collections import Counter, defaultdict
from copy import copy
from dataclasses import dataclass, field
from datetime import date
import hashlib
import json
from pathlib import Path
import re
import os
import tempfile
import traceback

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.utils import get_column_letter, column_index_from_string

from .config import GI_COLUMNS, ProjectPaths, SOURCE_HEADERS
from .conversion import Result, assemble
from .dropdowns import References, upload_gpc_representation
from .export import gi_sheet, write_value, copy_style, copy_dimension
from .flexible import FlexibleSource
from .gpc import GPCMatcher
from .issues import GTIN, ENGLISH, ARABIC, name_key, source_issues
from .mapping import detect, normalized
from .modes import general, md_general, import_mode, pharma
from .paths import create_run_folder, filename_component, require_ticket
from .references import WORKFLOWS
from .source import Product
from .text import clean_gtin, normalize, text, trim, arabic_text, clean_descriptions
from .language import correct, english_fields, english_issues, script

DESTINATIONS = ('MyGS1', 'GI', 'Import')
HELP = '622 GTINs → MyGS1; other GTINs → GI; blank GTINs with product data → MyGS1 Import.'
READY_NAMES = {'MyGS1':'MyGS1_Ready', 'GI':'GI_Ready', 'Import':'MyGS1_Import_Ready'}


def destination(gtin):
    value = clean_gtin(gtin)
    return 'Import' if value == '' else 'MyGS1' if value.startswith('622') else 'GI'


def family(options):
    from .modes import get_handler
    get_handler(options.mode)
    if options.mode == 'import':
        import_mode.label(options.import_type)
        return options.import_type
    return 'pharma' if options.mode == 'pharma' else 'md' if options.mode == 'md' else 'general'


@dataclass
class Layout:
    sheet: str
    header: int
    start: int
    columns: dict
    width: int
    required: tuple


@dataclass
class Configuration:
    path: Path | None = None
    layout: Layout | None = None
    references: References | None = None
    representation: str = 'title'
    error: str = ''
    drug_values: dict = field(default_factory=dict)


def first_existing(folder, names):
    return next((folder/name for name in names if (folder/name).is_file()), None)


def template_paths(options, product_family):
    folder = ProjectPaths(options.root).reference
    if product_family == 'pharma':
        upload = options.upload_template or options.template or pharma.configured_reference(options.root)
        imported = options.import_template or first_existing(folder, ('Pharma Import Template.xlsx',))
        gi = options.gi_template or upload  # Pharma's explicitly configured fields/lookups, never a General template.
    else:
        upload = options.upload_template or first_existing(folder, WORKFLOWS['md_general' if product_family=='md' else 'general'].templates)
        imported = options.import_template or first_existing(folder, WORKFLOWS['import_'+product_family].templates)
        gi = options.gi_template or first_existing(folder, WORKFLOWS['md' if product_family=='md' else 'gsync'].templates)
        if options.template:
            if options.mode=='import': imported=options.template
            elif options.mode=='general' or options.mode=='md' and options.general: upload=options.template
            else: gi=options.template
        if gi is None and product_family=='md':
            # Declared MD GI lookup-only fallback; it never becomes an MD upload template.
            gi = first_existing(folder, (WORKFLOWS['md'].lookup_reference,))
    return {'MyGS1':upload, 'GI':gi, 'Import':imported}


def inspect_layout(book, path, product_family, dest):
    if product_family=='pharma':
        if dest != 'Import':
            sheet, required = pharma.inspect_template(path)
            return Layout(sheet,1,6,{i:i+1 for i in range(22)},22,tuple(c-1 for c in required))
        expected = tuple(v for i,v in enumerate(pharma.HEADERS) if i!=1)
        sheets=[s for s in book if tuple(c.value for c in s[1])==expected]
        if len(sheets)!=1:
            raise ValueError('Configure a compatible Pharma Import template: expected Pharma columns without Barcode; General/MD Import templates are not substituted.')
        sheet=sheets[0]
        if sheet.cell(4,1).value!='Mandatory?' or not text(sheet.cell(5,1).value).startswith('Examples'):
            raise ValueError('Configure Pharma Import metadata: mandatory row 4, examples row 5, product row 6.')
        columns={field:col for col,field in enumerate((i for i in range(22) if i!=1),1)}
        flags={f:text(sheet.cell(4,c).value).casefold() for f,c in columns.items() if f!=0}
        if any(v not in ('yes','no') for v in flags.values()):
            raise ValueError('Configure Pharma Import mandatory-field instructions (Yes/No).')
        return Layout(sheet.title,1,6,columns,21,tuple(f for f,v in flags.items() if v=='yes'))
    required=general.REQUIRED if product_family=='general' else md_general.REQUIRED
    if dest=='Import':
        layout=import_mode.inspect_template(book)
        return Layout(layout.sheet,layout.header,layout.start,layout.columns,layout.width,required)
    if dest=='GI':
        return None
    if product_family=='md': md_general.inspect_template(path)
    if 'Barcodes' not in book: raise ValueError('Configured MyGS1 template has no Barcodes product sheet.')
    sheet=book['Barcodes']; mapping=detect(sheet,range(1,16))
    if mapping.row!=1 or any(mapping.columns.get(i)!=i+1 for i in range(1,16)) or sheet.max_column>17:
        raise ValueError('Configure MyGS1 output mapping: expected the existing 16-field upload structure.')
    if normalized(sheet.cell(5,1).value)!='examples': raise ValueError('Configure MyGS1 first product row; expected examples at row 5.')
    return Layout('Barcodes',1,6,{i:i+1 for i in range(16)},sheet.max_column,required)


def configure(path, options, product_family, dest):
    config=Configuration(Path(path) if path else None)
    try:
        if not path or not Path(path).is_file():
            raise ValueError(f'{product_family} {dest} reference template is not configured or does not exist: {path or "select a destination template"}')
        book=general.template_book(path)
        supplemental=None
        try:
            config.layout=inspect_layout(book,path,product_family,dest)
            matcher=GPCMatcher.load(options.gpc,options.minimum_score,options.minimum_lead) if dest=='GI' and options.gpc.is_file() else None
            if dest=='GI' and product_family!='pharma':
                translated=ProjectPaths(options.root).reference/'Upload Mygs1.xlsx'
                if translated.is_file():supplemental=load_workbook(translated,read_only=True,data_only=True)
            config.references=References(book,matcher=matcher,supplemental=supplemental,unit_minimum=options.unit_minimum if options.unit_minimum is not None else 90,
                unit_lead=options.unit_lead,country_minimum=options.country_minimum,country_lead=options.country_lead,
                gpc_minimum=options.minimum_score,gpc_lead=options.minimum_lead)
            # An absent lookup is configuration, not permission to accept unmapped values.
            for label in ('unit','gpc','country'):
                if not getattr(config.references,label).entries:
                    raise ValueError(f'{dest} reference has no configured {label} values')
            if dest!='GI':
                config.representation=upload_gpc_representation(book,config.references,config.layout.sheet,config.layout.columns.get(12,13))
            if product_family=='pharma':
                if 'Source table' not in book:raise ValueError(f'Configure Pharma {dest} drug type/dosage lookup table.')
                table=book['Source table']
                config.drug_values={text(table.cell(2,c).value):{text(table.cell(r,c).value) for r in range(3,table.max_row+1) if not general.blank(table.cell(r,c).value)} for c in range(1,table.max_column+1) if not general.blank(table.cell(2,c).value)}
        finally:
            book.close()
            if supplemental:supplemental.close()
    except Exception as error:
        config.error=str(error)
    return config


def description_duplicates(products):
    """Use components, not generated names. Incomplete language keys never form groups."""
    groups={GTIN:defaultdict(list), ENGLISH:defaultdict(list), ARABIC:defaultdict(list)}
    for p in products:
        values=p.values
        if text(values[1]): groups[GTIN][text(values[1])].append(p.row)
        for issue,b,f,v,english in ((ENGLISH,3,5,7,True),(ARABIC,4,6,8,False)):
            if any(general.blank(values[i]) for i in (b,f,9,10)): continue
            key=(name_key(text(values[b]),english),name_key(text(values[f]),english),name_key(text(values[v]),english),
                 general.quantity_key(values[9]),name_key(text(values[10]),english))
            groups[issue][key].append(p.row)
    result={p.row:[] for p in products}
    for issue,buckets in groups.items():
        for rows in buckets.values():
            if len(rows)>1:
                for row in rows: result[row].append(issue)
    return result


def read_pharma_extras(source, profile):
    configured=(profile or {}).get('pharma_columns',{})
    columns={}
    for field in pharma.EXTRA:
        matches=[c.column for c in source.sheet[source.header_row] if text(c.value).casefold()==field.casefold()]
        col=configured.get(field,matches[0] if len(matches)==1 else None)
        if col is not None and (type(col) is not int or not 1<=col<=source.width): raise ValueError(f'Invalid Pharma mapping for {field}')
        columns[field]=col
    assigned=[c for c in columns.values() if c]+[c for c in source.columns if c]
    if len(set(assigned))!=len(assigned): raise ValueError('Confirm Pharma mapping: each source column must supply one output field.')
    return {p.row:[source.value(p.row,columns[f]) if columns[f] else None for f in pharma.EXTRA] for p in source.products}


def add_diagnostics(book, source, products, dest, issues, audit):
    name='Routing Diagnostics'
    if name in book: del book[name]
    sheet=book.create_sheet(name)
    headers=['Source File','Source Worksheet','Original Row','Intended Destination','Cleaned GTIN','Issue Reasons','Reference Diagnostics',
             'Original Source Headers','Original Source Values']
    for c,value in enumerate(headers,1): write_value(sheet.cell(1,c),value)
    for r,p in enumerate(products,2):
        values=[str(source.path.resolve()),source.sheet.title,p.row,dest,text(p.values[1]),'; '.join(issues[p.row]),
                json.dumps([a for a in audit if a['row']==p.row],ensure_ascii=False,default=str),
                json.dumps([source.sheet.cell(source.header_row,c).value for c in range(1,source.width+1)],ensure_ascii=False,default=str),
                json.dumps(source.raw_rows[p.row],ensure_ascii=False,default=str)]
        for c,value in enumerate(values,1): write_value(sheet.cell(r,c),value)


def export_upload(path, config, source, products, records, dest, issues, audit, *, feedback=False):
    layout=config.layout;book=general.template_book(config.path)
    expected=[]
    try:
        sheet=book[layout.sheet]
        book.active=book.sheetnames.index(layout.sheet)
        width=layout.width
        if feedback:
            issue_column=width+1
            # Some upload templates already reserve Q for Issues.
            if text(sheet.cell(layout.header,width).value).casefold() == 'issues':
                issue_column=width
            width=max(width,issue_column)
            for row,label in enumerate(('Issues','Business-facing issue details',"Combined issues separated by ';'",'No','Example issue summary'),layout.header):
                write_value(sheet.cell(row,issue_column),label)
            sheet.column_dimensions[get_column_letter(issue_column)].width=65
        styles={c:copy(sheet.cell(layout.start,c)._style) for c in range(1,layout.width+1)}
        for row in sheet.iter_rows(min_row=layout.start):
            for cell in row: cell.value=None;cell.comment=None;cell.hyperlink=None
        for target,p in enumerate(products,layout.start):
            for field,col in layout.columns.items():
                cell=sheet.cell(target,col);cell._style=copy(styles[col]);write_value(cell,records[p.row][field])
                if field==1:cell.number_format='@'
                if field==17 and sheet.cell(layout.header,col).value == 'Drug Registration Date':
                    pharma.format_registration_date(cell)
            if feedback:
                write_value(sheet.cell(target,issue_column),'; '.join(issues[p.row]))
            expected.append([sheet.cell(target,c).value for c in range(1,width+1)])
        for validation in sheet.data_validations.dataValidation:
            for area in list(validation.sqref.ranges):
                if area.max_row>=layout.start and area.max_row<len(products)+layout.start-1:
                    validation.sqref.remove(area);extended=CellRange(str(area));extended.max_row=len(products)+layout.start-1;validation.add(str(extended))
        add_diagnostics(book,source,products,dest,issues,audit)
        save_routed(book, path, layout.sheet, layout.start, expected, width)
    finally: book.close()


def save_routed(book, path, title, start, expected, width):
    """Publish only a completely saved and reopened workbook, on the same drive."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(prefix='.export-', suffix='.xlsx', dir=path.parent)
    os.close(handle)
    try:
        book.save(temporary)
        verify_output(temporary, title, start, expected, width)
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)


def verify_output(path, title, start, expected, width):
    book=load_workbook(path,read_only=True,data_only=False)
    try:
        sheet=book[title]
        actual=[r for r in sheet.iter_rows(min_row=start,max_col=width,values_only=True) if any(v is not None for v in r)]
        if len(actual)!=len(expected): raise ValueError(f'Saved row counts do not reconcile: {path}')
        for row,wanted in zip(actual,expected):
            for a,b in zip(row,wanted):
                if a!=b and not (a is None and b=='') and not (hasattr(a,'date') and a.date()==b):
                    raise ValueError(f'Saved product value differs: {path}')
        if book['Routing Diagnostics'].max_row-1!=len(expected): raise ValueError(f'Saved row identities do not reconcile: {path}')
    finally:book.close()


def export_gi(path, config, source, products, generated, dest, issues, audit):
    reference=general.template_book(config.path) if config.path else None
    book=Workbook()
    try:
        sheet=gi_sheet(book,reference)
        expected=[generated[p.row] for p in products]
        for r,values in enumerate(expected,2):
            for c,value in enumerate(values,1):
                cell=sheet.cell(r,c);write_value(cell,value);cell.number_format='dd/mm/yyyy' if c==16 else '@'
        add_diagnostics(book,source,products,dest,issues,audit)
        save_routed(book, path, 'GI_template', 2, expected, 24)
    finally:
        book.close()
        if reference:reference.close()


def export_source_issue(path, source, products, dest, issues, audit):
    """GI issues retain the actual source headers, metadata, column order and values."""
    book=Workbook();sheet=book.active;sheet.title='Source Issues'
    try:
        labels=[source.sheet.cell(source.header_row,c).value for c in range(1,source.width+1)]
        issue_col=getattr(source,'columns',[None])[0]
        reuse=issue_col==1
        headers=list(labels) if reuse else ['Issue']+labels
        headers[0]='Issue'
        for col,value in enumerate(headers,1):write_value(sheet.cell(1,col),value)
        expected=[]
        for target,p in enumerate(products,2):
            original=list(source.raw_rows[p.row])
            row=original if reuse else ['']+original
            row[0]='; '.join(dict.fromkeys(issues[p.row]))
            expected.append(row)
            for col,value in enumerate(row,1):
                cell=sheet.cell(target,col)
                original_col=col if reuse else col-1
                if original_col>=1:copy_style(source.sheet.cell(p.row,original_col),cell)
                write_value(cell,value)
                if headers[col-1] == 'Drug Registration Date':
                    pharma.format_registration_date(cell)
                    row[col-1] = cell.value
        for key,dimension in source.sheet.column_dimensions.items():
            shifted=get_column_letter(column_index_from_string(key)+(0 if reuse else 1))
            sheet.column_dimensions[shifted]=copy_dimension(dimension,sheet,shifted)
        add_diagnostics(book,source,products,dest,issues,audit)
        save_routed(book,path,'Source Issues',2,expected,len(headers))
    finally:
        book.close()


def convert_file(path, options, configuration_cache=None):
    path=Path(path).resolve()
    if not path.is_file():raise ValueError(f'Input workbook no longer exists: {path}. Replace or remove this attachment.')
    from .readers import EXTENSIONS
    if path.suffix.lower() not in EXTENSIONS:raise ValueError('Supported input formats: .xlsx, .xlsm, .xls, .xlsb.')
    before=hashlib.sha256(path.read_bytes()).hexdigest()
    product_family=family(options)
    selected=(options.pharma_profiles or {}).get(str(path),options.mapping_profile)
    if selected and not isinstance(selected,dict):selected=json.loads(Path(selected).read_text(encoding='utf-8'))
    source=FlexibleSource(path,options.data_start_row,options.header_minimum,options.header_lead,options.sheet_name,
                          selected,options.sheet_selector,options.mapping_selector,routing=True,allow_empty=True)
    try:
        return process_source(path,options,product_family,source,selected,before,configuration_cache)
    finally:source.close()


def process_source(path, options, product_family, source, profile, before, configuration_cache=None):
    # Feedback text alone is not a product. Unmapped descriptive columns still
    # establish products, including Pharma's additional drug fields.
    ignored={source.columns[0]} if source.columns[0] else set()
    ignored.update(c.column for c in source.sheet[source.header_row] if normalized(c.value) in {'issues','detected issues'})
    source.products=[p for p in source.products if any(text(v) for c,v in enumerate(source.raw_rows[p.row],1) if c not in ignored)]
    if source.columns[0] and normalized(source.sheet.cell(source.header_row,source.columns[0]).value) in {'issues','detected issues'}:
        # Generated feedback is recalculated from corrected product values. Explicit
        # Existing Issues / # Issues Margin remain source business issues.
        for p in source.products:p.values[0]=None
    routes={p.row:'Review' if p.row in source.gtin_reviews else destination(p.values[1]) for p in source.products}
    paths=template_paths(options,product_family)
    cache=configuration_cache if configuration_cache is not None else {}
    configs={}
    for dest in DESTINATIONS:
        if dest not in routes.values():continue
        key=(product_family,dest,str(paths[dest]))
        if key not in cache:cache[key]=configure(paths[dest],options,product_family,dest)
        configs[dest]=cache[key]
    # Resolve comparisons across the entire source before separating outputs. A configured
    # destination supplies its own canonical values; unresolved units do not form name keys.
    fallback=next((c.references for c in configs.values() if not c.error),None)
    records={};resolved=[];audit=[];generated={};issues={};details={}
    unit_labels=defaultdict(set)
    for config in configs.values():
        if config.references:
            for entry in config.references.unit.entries:
                if entry.code:unit_labels[entry.code].add(normalize(entry.english))
    unit_equivalents=defaultdict(set)
    for labels in unit_labels.values():
        for label in labels:unit_equivalents[label].add(min(labels))
    extras=read_pharma_extras(source,profile) if product_family=='pharma' else {}
    per_file_ids={Path(key).resolve():value for key,value in (options.company_ids or {}).items()}
    company=path.stem if re.fullmatch('[0-9]+',path.stem) else per_file_ids.get(path,options.company_id)
    company_valid=isinstance(company,str) and re.fullmatch('[0-9]+',company)
    effective_exception=options.exception and not (options.mode=='md' and options.general or options.mode=='import' and options.import_type=='md')
    for p in source.products:
        dest=routes[p.row];config=configs.get(dest)
        p.values, brand_review = correct(p.values)
        p.values = clean_descriptions(p.values,product_family)
        found=list(source_issues(p.values[0],effective_exception));messages=[]
        affected=english_fields(p.values,SOURCE_HEADERS)
        # An English word in the Arabic brand has its own precise issue. Keep
        # brand review only when a separate English-brand/script problem remains.
        if brand_review and (script(p.values[3]) in ('ar','mixed') or 'Brand Name Arabic' not in affected):
            found.append('Brand Language Review')
        source_components=any(field in affected for field in ('Brand Name Arabic','Functional Name Arabic','Variant Arabic'))
        language=english_issues(p.values,SOURCE_HEADERS)
        found.extend(language);messages.extend(language.values())
        if dest=='Review':found.append('Routing Review');messages.append(source.gtin_reviews[p.row])
        if config and config.error:found.append('Configuration Review');messages.append(config.error)
        refs=config.references if config and not config.error else fallback
        values=list(p.values);gpc=None;unit=None
        if refs:
            values,unit,gpc,diagnostics=refs.resolve(values,source.sheet.title,p.row,upload=dest!='GI',gpc_representation=config.representation if config else 'title')
            audit.extend(dict(d,destination=dest) for d in diagnostics)
            for d in diagnostics:
                if d['status']=='review':found.append('GPC Review' if d['field']=='GPC' else 'Mapping Review');messages.append(f"{d['field']}: {d['reason']}")
        elif dest!='Review':
            found.append('Configuration Review');messages.append('No compatible reference values are configured for this product family.')
        comparison=list(values)
        if dest=='Review':comparison[1]=None
        if unit and unit.status=='accepted':
            label=normalize(unit.english);equivalents=unit_equivalents.get(label,{label})
            comparison[10]=next(iter(equivalents)) if len(equivalents)==1 else None
        else:comparison[10]=None
        resolved.append(Product(p.row,comparison))
        if p.row in source.quantity_reviews:found.append('Mapping Review');messages.append(str(source.quantity_reviews[p.row]))
        extra=list(extras.get(p.row,[]))
        if product_family=='pharma':
            extra=[(arabic_text(v) if 'Arabic' in field else trim(v)) if isinstance(v,str) and field.startswith('Pack Info') else v for v,field in zip(extra,pharma.EXTRA)]
            language=english_issues(extra,pharma.EXTRA)
            found.extend(language);messages.extend(language.values())
        row=values+extra;records[p.row]=row
        if config and not config.error:
            if product_family=='pharma':
                required=config.layout.required
            elif dest=='GI':required=()  # Established GI conversion requires mapped references, not upload-only fields.
            else:required=config.layout.required
            missing=[(pharma.HEADERS if product_family=='pharma' else SOURCE_HEADERS)[i] for i in required if general.blank(row[i]) and not (dest=='Import' and i==1)]
            if missing:found.append('Empty Cells');messages.append('Missing '+', '.join(missing))
            if product_family=='pharma':
                from .pharma_conversion import validation_errors
                errors=validation_errors(row)
                if text(row[18]) and text(row[18]) not in config.drug_values:errors.append('Product Type Review')
                if text(row[19]) and text(row[19]) not in config.drug_values.get(text(row[18]),set()):errors.append('Dosage Form Review')
                if errors:found.append('Invalid Data');messages.extend(errors)
        if dest=='GI':
            if not company_valid:found.append('Configuration Review');messages.append('GI requires an entirely numeric source filename or explicit per-file Company ID; Ticket ID is never used.')
            if not gpc or gpc.status!='accepted' or not gpc.code:
                found.append('GPC Review');messages.append('GI category_code requires an accepted exact BrickCode.')
            warnings=set();units={normalize(unit.english):unit.arabic} if unit and unit.english else {}
            generated[p.row]=assemble(values,company or '',gpc.code if gpc and gpc.code else '',options.processing_date or date.today(),units,warnings,
                                      'pharma' if product_family=='pharma' else 'md' if product_family=='md' else 'gsync',True)
        if p.row in generated:
            # The composed Arabic name repeats its brand/function/variant; do
            # not export an additional issue file for the same source defect.
            language=english_issues(generated[p.row],GI_COLUMNS,
                                    ignore=('arabic_name',) if source_components else ())
            found.extend(language);messages.extend('Generated: '+message for message in language.values())
        issues[p.row]=list(dict.fromkeys(found));details[p.row]=messages
    if not effective_exception:
        duplicates=description_duplicates(resolved)
        for row,found in duplicates.items():
            for issue in found:
                category='Duplicate GTINs' if issue==GTIN else 'Duplicate Data'
                if category not in issues[row]:issues[row].append(category)
                details[row].append(issue)
    ready={dest:[p for p in source.products if routes[p.row]==dest and not issues[p.row]] for dest in DESTINATIONS}
    rejected=[p for p in source.products if issues[p.row]]
    if len(source.products)!=sum(map(len,ready.values()))+len(rejected):raise ValueError('Routing reconciliation failed.')
    run=create_run_folder(options.output_dir,options.ticket_id,path.stem);ticket=filename_component(options.ticket_id)
    outputs={};issue_files={};exports={}
    diagnostics={row:list(dict.fromkeys(issues[row]+details[row])) for row in issues}
    for dest,products in ready.items():
        if not products:continue
        target=run/f'{READY_NAMES[dest]}_{len(products)}_{ticket}.xlsx'
        if dest=='GI':export_gi(target,configs[dest],source,products,generated,dest,diagnostics,audit)
        else:export_upload(target,configs[dest],source,products,records,dest,diagnostics,audit)
        outputs[dest]=target;exports[dest]=[p.row for p in products]
    # Feedback always uses the family's editable upload template, including GI
    # failures, rather than a bare source-data workbook.
    issue_config=None
    if rejected and paths['MyGS1'] and Path(paths['MyGS1']).is_file():
        issue_book=general.template_book(paths['MyGS1'])
        try:
            issue_config=Configuration(Path(paths['MyGS1']),inspect_layout(issue_book,paths['MyGS1'],product_family,'MyGS1'))
        finally:issue_book.close()
    for dest in (*DESTINATIONS,'Review'):
        selected=[p for p in rejected if routes[p.row]==dest]
        for issue in sorted({i for p in selected for i in issues[p.row]}):
            affected=[p for p in selected if issue in issues[p.row]]
            target=run/f'{filename_component(issue)}_{dest}_{len(affected)}_{ticket}.xlsx'
            if issue_config:
                returned={p.row:clean_descriptions(p.values,product_family)+list(extras.get(p.row,[])) for p in affected}
                if product_family=='pharma':
                    for row in returned.values():
                        row[20]=trim(row[20]);row[21]=arabic_text(row[21])
                export_upload(target,issue_config,source,affected,returned,dest,diagnostics,audit,feedback=True)
            else:
                export_source_issue(target,source,affected,dest,issues,audit)
            issue_files[f'{issue}_{dest}']=target
    after=hashlib.sha256(path.read_bytes()).hexdigest()
    if before!=after:raise ValueError('Source workbook changed during routing.')
    saved_ready=[]
    for dest,target in outputs.items():
        book=load_workbook(target,read_only=True)
        try:
            identities=[(r[0],r[1],r[2],r[3]) for r in book['Routing Diagnostics'].iter_rows(min_row=2,values_only=True)]
            expected=[(str(path),source.sheet.title,p.row,dest) for p in ready[dest]]
            if identities!=expected:raise ValueError(f'Saved {dest} identities/order do not reconcile.')
            saved_ready.extend(r[2] for r in identities)
        finally:book.close()
    saved_rejected=set()
    for target in issue_files.values():
        book=load_workbook(target,read_only=True)
        try:
            identities=list(book['Routing Diagnostics'].iter_rows(min_row=2,values_only=True))
            rows=[r[2] for r in identities]
            if len(rows)!=len(set(rows)):raise ValueError('A source row occurs twice in an issue workbook.')
            saved_rejected.update(rows)
        finally:book.close()
    if len(saved_ready)!=len(set(saved_ready)) or set(saved_ready)&saved_rejected or saved_rejected!={p.row for p in rejected}:
        raise ValueError('Reopened destination/issue coverage does not reconcile.')
    trace=dict(workflow=product_family,input_path=str(path),selected_sheet=source.sheet.title,header_row=source.header_row,
               first_product_row=source.start,field_mapping=source.mapping_details,source_sha256=before,source_unchanged=True,
               templates={d:str(p) if p else None for d,p in paths.items()},configuration_errors={d:c.error for d,c in configs.items() if c.error},
               record_identities=[[str(path),source.sheet.title,p.row] for p in source.products],destinations=routes,
               ready_source_rows=exports,rejected_source_rows=[p.row for p in rejected],row_issues=issues,details=details,
               reference_value_mappings=audit,original_source_values=source.raw_rows,company_id=company if company_valid else None)
    trace.update(source_product_count=len(source.products),candidate_counts={d:sum(v==d for v in routes.values()) for d in DESTINATIONS},
                 ready_counts={d:len(p) for d,p in ready.items()},unique_rejected_count=len(rejected),
                 outputs={d:str(p) for d,p in outputs.items()},issue_files={i:str(p) for i,p in issue_files.items()})
    audit_path=run/'routing_audit.json';audit_path.write_text(json.dumps(trace,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
    counts=dict(Counter(i for p in rejected for i in issues[p.row]));candidate_counts={d:sum(v==d for v in routes.values()) for d in DESTINATIONS}
    return Result(len(source.products),sum(map(len,ready.values())),counts,counts.get('GPC Review',0),{}, {},source.warnings,
        next(iter(outputs.values()),None),ticket_id=options.ticket_id,rejected_count=len(rejected),issue_files=issue_files,run_dir=run,
        row_issues=issues,exception=effective_exception,source_trace=trace,category_counts=counts,audit_path=audit_path,
        outputs=outputs,candidate_counts=candidate_counts,ready_counts={d:len(p) for d,p in ready.items()},configuration_count=counts.get('Configuration Review',0))


def result_lines(result):
    return [f'Product family: {result.source_trace["workflow"]}',f'Ticket ID: {result.ticket_id}',f'Exception: {"Enabled" if result.exception else "Disabled"}',HELP,
            f'Total products read: {result.input_count}',
            *[f'{d}: candidates={result.candidate_counts[d]}, ready={result.ready_counts[d]}' for d in DESTINATIONS],
            f'Unique rejected/configuration-blocked rows: {result.rejected_count}',
            *[f'Configuration review: {dest}: {message}' for dest,message in result.source_trace['configuration_errors'].items()],
            *[f'Configuration review: source row {row}, {result.source_trace["destinations"][row]}: '+ '; '.join(result.source_trace['details'][row])
              for row,issues in result.row_issues.items() if 'Configuration Review' in issues],
            *[f'{issue}: {count}' for issue,count in result.category_counts.items()],
            f'Reconciled: {result.input_count} = '+ ' + '.join(str(result.ready_counts[d]) for d in DESTINATIONS)+f' + {result.rejected_count}',
            *[f'{dest} ready output: {path}' for dest,path in result.outputs.items()],
            *[f'{issue}: {path}' for issue,path in result.issue_files.items()],f'Row audit: {result.audit_path}',f'Run folder: {result.run_dir}']


def run_files(files, options, emit):
    require_ticket(options.ticket_id);family(options)
    if options.general and options.mode!='md':raise ValueError('--general is supported only with --mode md.')
    if options.exception and (options.mode=='md' and options.general):raise ValueError(md_general.EXCEPTION_ERROR)
    if options.exception and options.mode=='import' and options.import_type=='md':raise ValueError(import_mode.EXCEPTION_ERROR)
    files=[Path(p) for p in files if not Path(p).name.startswith('~$')];failures=0;configuration_cache={}
    emit(dict(kind='log',message=HELP))
    for index,path in enumerate(files,1):
        emit(dict(kind='start_file',path=path,index=index,total=len(files)))
        try:
            result=convert_file(path,options,configuration_cache)
            emit(dict(kind='result',path=path,result=result,mode='routed'))
            for line in result_lines(result):emit(dict(kind='log',message=line))
            # Configuration review is an actionable batch failure, even when other
            # destinations succeeded. Ordinary validation-only issue exports are successful runs.
            if result.configuration_count:failures+=1
        except Exception as error:
            failures+=1
            emit(dict(kind='log',message=traceback.format_exc()))
            emit(dict(kind='file_error',path=path,message=str(error)))
        emit(dict(kind='progress',completed=index,total=len(files)))
    return failures
