"""Flexible Gsync/Import source adapter; profiles describe columns, never values."""
import json
import re
from pathlib import Path
from .readers import read_book
from .config import SOURCE_HEADERS, GI_COLUMNS
from .mapping import map_row, normalized, data_start, metadata_row, APPROVED
from .source import Source, SourceError, Product, has_formulas
from .text import text, identifier, clean_gtin, example_gtin, replace_fractions


class SheetChoice(SourceError):
    def __init__(self, counts):
        self.counts, self.candidates = counts, list(counts)
        super().__init__(f"Multiple product worksheets: {counts}. Select --sheet.")


class MappingChoice(SourceError):
    def __init__(self, context):
        self.context = context
        super().__init__(f"{context['sheet']}!row {context['header_row']}: mapping confirmation required: "
                         + '; '.join(context['problems']) + '. Use the GUI or --mapping-profile.')


ALIASES = {"trade name english": 3, "trade name arabic": 4, "ean": 1, "english brand": 3, "arabic brand": 4,
           "english functional name": 5, "arabic functional name": 6,
           "english variant": 7, "arabic variant": 8, "part number": 13,
           "gpc code": 12, "gpc title": 12, "brickcode": 12, "bricktitle": 12,
           "country": 11, "country/target market": 11,
           "existing issues": 0, "detected issues": 0, "issues": 0, "issue": 0}
ALIASES = {normalized(key): value for key, value in ALIASES.items()}
ALIASES.update({'barocode': 1, 'brand en': 3, 'brand arabi': 4, 'func en': 5,
                'func ara': 6, 'fync ara': 6, 'variant en': 7, 'variant aran': 8})
AMBIGUOUS = {"name", "description", "size", "code", "description english", "description arabic"}


EXPORT_FIELDS = {10: 'unit of measures', 11: 'target market', 12: 'gpc'}


def customer_export(labels):
    return {'brand english', 'functional name english', 'net content'} <= set(labels)


def headers(values, row, minimum, lead):
    mapped = map_row(values, row, minimum, lead)
    labels = [normalized(v) for v in values]
    aliases = ALIASES
    # Short labels are ambiguous outside the standard barcode template.
    if (labels[1:3] in (['barcode', 'type'], ['barocode', 'type'])
            and len(labels) >= 13 and labels[10] == 'uom' and labels[12] == 'gpc'):
        aliases = {**aliases, 'net': 9, 'tam': 11}
    if {'sku', 'vairant english', 'barcode', 'functional name english', 'unit of measure',
        'net', 'target', 'brand', 'gpc'} <= set(labels):
        aliases = {**aliases, 'vairant english': 7, 'net': 9, 'target': 11, 'brand': 3}
    if customer_export(labels):
        aliases = {**ALIASES, 'brand english': 3, 'brand arabic': 4}
        for field, name in EXPORT_FIELDS.items():
            preferred = name + ' english'
            aliases[preferred if preferred in labels else name + ' arabic'] = field
    pharma_table = sum(normalized(v) in {'drug registration number', 'drug registration date',
                                       'dosage form', 'pack info english', 'pack info arabic'}
                       for v in values) >= 2
    # Enter Data Below is a template marker, not an explicitly labelled issue field.
    if 0 in mapped.columns and normalized(values[mapped.columns[0]-1]) == 'enter data below':
        del mapped.columns[0]
        mapped.details.pop(SOURCE_HEADERS[0], None)
    for col, value in enumerate(values, 1):
        field = aliases.get(normalized(value))
        if field is None:
            continue
        if field in mapped.columns and mapped.columns[field] != col:
            mapped.problems[field] = f"Multiple source columns for {SOURCE_HEADERS[field]}"
        else:
            mapped.columns[field] = col
            mapped.problems.pop(field, None)
            mapped.details[SOURCE_HEADERS[field]] = dict(column=col, source_header=str(value), method='alias', score=100, runner_up=0)
    for field, label in enumerate(SOURCE_HEADERS):
        candidates = [col for col, value in enumerate(values, 1)
                      if normalized(value) != 'enter data below'
                      and not (field == 2 and normalized(value) == 'product type'
                               and pharma_table)
                      and (normalized(value) == normalized(label)
                           or normalized(value) in APPROVED[field]
                           or aliases.get(normalized(value)) == field)]
        if len(candidates) > 1:
            mapped.problems[field] = f'Multiple source columns for {label}: {candidates}'
    return mapped


def profile(context, columns, quantity_rule=None):
    return dict(version=1, headers=context['headers'], columns={str(k): v for k, v in columns.items()},
                quantity_rule=quantity_rule)


class FlexibleSource(Source):
    flexible = True

    def __init__(self, path, data_start_row=None, header_minimum=95, header_lead=5,
                 sheet_name=None, mapping_profile=None, sheet_selector=None, mapping_selector=None, *, import_mode=False, allow_empty=False, routing=False):
        self.path = Path(path)
        self.book = read_book(path, data_only=False)
        self.cached = read_book(path, data_only=True) if has_formulas(self.book) else self.book
        self.warnings = []
        try:
            candidates = {}
            for sheet in self.book:
                # Output/reference roles are not product sources. Arbitrary product names remain valid.
                first = list(sheet[1])
                if [c.value for c in first[:24]] == GI_COLUMNS:
                    continue
                role_headers = {normalized(c.value) for c in first}
                lookup_markers = {'gpc english', 'gpc arabic', 'gpc code',
                                  'unitofmeasure english', 'unitofmeasure arabic',
                                  'country name english', 'country name enaglish', 'country name arabic', 'country code'}
                product_markers = APPROVED[1] | APPROVED[3] | APPROVED[5] | {'ean', 'english brand'}
                if len(role_headers & lookup_markers) >= 2 and not role_headers & product_markers and not customer_export(role_headers):
                    continue
                matches = []
                for cells in sheet.iter_rows():
                    if matches and len(matches[-1].columns) >= 5 and cells[0].row > matches[-1].row + 4:
                        break
                    values = [c.value for c in cells]
                    if normalized(values[0]) in {'example', 'examples', 'sample', 'sample data'}:
                        continue
                    if not any(isinstance(v,str) and any(c.isalpha() for c in v) for v in values):
                        continue
                    if any('dropdown' in normalized(v).replace(' ','') or normalized(v) in {'brick title', 'unitofmeasure english'} for v in values) and not any(normalized(v) in {'barcode','gtin','ean'} for v in values):
                        continue
                    mapped = headers(values, cells[0].row, header_minimum, header_lead)
                    # A product's type can look like a standalone GTIN header.
                    barcode = mapped.columns.get(1)
                    if (barcode and len(mapped.columns) == 1 and normalized(values[barcode-1]) == 'gtin'
                            and any(re.fullmatch(r'[0-9]{8,14}', text(v)) for v in values)):
                        continue
                    if (len(mapped.columns) >= 2 and ({1, 3, 5, 13} & mapped.columns.keys())
                            or {2, 10, 12} <= mapped.columns.keys()
                            or 1 in mapped.columns
                            or sum(normalized(v) in AMBIGUOUS for v in values) >= 2):
                        matches.append(mapped)
                if not matches:
                    continue
                mapped = max(matches, key=lambda m: (len(m.columns), -m.row))
                start = data_start_row or data_start(sheet, mapped)
                rows = self.actual_rows(sheet, start, mapped.columns.get(1))
                signature = [normalized(c.value) for c in sheet[mapped.row]]
                if customer_export(signature):
                    rows = [r for r in rows if not all(normalized(sheet.cell(r, c).value) == label
                                                       for c, label in enumerate(signature, 1) if label)]
                    if rows:
                        start = rows[0]
                if rows or import_mode or allow_empty:
                    candidates[sheet.title] = (mapped, start, rows)
            if any(candidate[2] for candidate in candidates.values()):
                candidates = {name: candidate for name, candidate in candidates.items() if candidate[2]}
            counts = {name: len(v[2]) for name, v in candidates.items()}
            if sheet_name is None:
                if len(candidates) > 1:
                    if sheet_selector:
                        sheet_name = sheet_selector(self.path, list(counts), counts)
                        if sheet_name not in candidates:
                            raise SourceError('Worksheet selection cancelled.')
                    else:
                        raise SheetChoice(counts)
                elif candidates:
                    sheet_name = next(iter(candidates))
            if sheet_name not in candidates:
                raise SourceError('No populated product table detected in the selected worksheet/workbook. Check headers or --sheet.')
            mapped, self.start, rows = candidates[sheet_name]
            self.header_row = mapped.row
            if self.start <= self.header_row:
                raise SourceError('Data start row must be below the detected header.')
            self.sheet = self.book[sheet_name]
            self.values_sheet = self.cached[sheet_name]
            self.width = max((c.column for cells in self.sheet for c in cells if c.value is not None), default=1)
            labels = [self.sheet.cell(mapped.row, col).value for col in range(1, self.width+1)]
            if routing:
                barcode = mapped.columns.get(1)
                if not ({1, 3, 5, 13} & mapped.columns.keys()) and {2, 10, 12} <= mapped.columns.keys():
                    mapped.problems[1] = 'Product type, unit and GPC found. Confirm the barcode column or its absence.'
                if barcode and any(normalized(self.values_sheet.cell(r, barcode).value)
                                   in {'gtin', 'gln'} for r in rows):
                    mapped.problems[1] = 'Barcode column contains product type labels. Confirm the barcode mapping.'
                possible=[c for c,v in enumerate(labels,1) if normalized(v) in APPROVED[1] | {'barcode','ean','bar code','upc','ean13','ean 13','gtin 13','gtin14','gtin 14'}]
                if len(possible)>1:
                    mapped.problems[1]=f'Ambiguous Barcode/GTIN columns {possible}; confirm before routing'
                elif possible and 1 not in mapped.columns:
                    mapped.problems[1]=f'Possible GTIN column {possible[0]} needs confirmed mapping before routing'
            problems = [problem for field,problem in mapped.problems.items() if not import_mode or field not in (0,1,15)]
            keys = [normalized(v) for v in labels]
            ambiguous = AMBIGUOUS
            if customer_export(keys):
                ambiguous = ambiguous - {'description english', 'description arabic'}
            problems += [f"Unresolved column {i}: {v}" for i, v in enumerate(labels, 1)
                         if normalized(v) in ambiguous and i not in mapped.columns.values()]
            if 1 not in mapped.columns and not import_mode and not routing:
                problems.append('Identify Barcode/GTIN (or explicitly confirm it is absent)')
            if not import_mode and 9 in mapped.columns and any(re.search(r'[^\d\s.,+\-]', text(self.values_sheet.cell(r,mapped.columns[9]).value)) for r in rows):
                problems.append('Net Content includes text: confirm an explicit quantity/unit parsing rule or leave these rows for Mapping Review')
            context = dict(sheet=sheet_name, header_row=mapped.row, count=len(rows),
                           headers=[normalized(v) for v in labels], labels=[text(v) for v in labels],
                           columns=mapped.columns, details=mapped.details, problems=problems,
                           samples={c: [text(self.values_sheet.cell(r,c).value) for r in rows[:3]] for c in range(1,self.width+1)})
            selected = None
            if mapping_profile:
                selected = mapping_profile if isinstance(mapping_profile,dict) else json.loads(Path(mapping_profile).read_text(encoding='utf-8'))
            elif problems:
                if mapping_selector:
                    selected = mapping_selector(self.path, context)
                    if selected is None:
                        raise SourceError('Mapping confirmation cancelled.')
                else:
                    raise MappingChoice(context)
            self.quantity_rule = None
            if selected is not None:
                if selected.get('version') != 1 or selected.get('headers') != context['headers']:
                    raise SourceError('Mapping profile header structure does not match this worksheet; confirm a new profile.')
                columns = {int(k): v for k,v in selected['columns'].items() if v is not None}
                if any(k not in range(16) or type(v) is not int or not 1 <= v <= self.width for k,v in columns.items()):
                    raise SourceError('Invalid mapping profile field/column.')
                if len(set(columns.values())) != len(columns):
                    raise SourceError('A source column cannot supply multiple canonical fields.')
                mapped.columns = columns
                mapped.details = {SOURCE_HEADERS[k]: dict(column=v, source_header=labels[v-1], method='confirmed', score=100, runner_up=0)
                                  for k,v in columns.items()}
                self.quantity_rule = selected.get('quantity_rule')
                if self.quantity_rule not in (None, 'number_then_unit'):
                    raise SourceError('Unsupported quantity parsing rule.')
            self.columns = [mapped.columns.get(i) for i in range(16)]
            self.mapping_details = mapped.details
            for i,label in enumerate(SOURCE_HEADERS):
                self.mapping_details.setdefault(label, dict(column=None, source_header=None, method='unmapped', score=0, runner_up=0))
            self.unmapped_headers = [f'{i}: {v}' for i,v in enumerate(labels,1) if i not in mapped.columns.values()]
            fallbacks = {}
            if customer_export(keys):
                for field, name in EXPORT_FIELDS.items():
                    col = self.columns[field]
                    arabic = name + ' arabic'
                    if col and keys[col-1] == name + ' english' and keys.count(arabic) == 1:
                        fallback = keys.index(arabic) + 1
                        if fallback not in self.columns:
                            fallbacks[field] = fallback
                            self.mapping_details[SOURCE_HEADERS[field]]['fallback_column'] = fallback
            self.raw_rows, self.products, self.quantity_reviews = {}, [], {}
            self.gtin_reviews = {}
            for row in rows:
                raw = []
                for col in range(1,self.width+1):
                    try:
                        raw.append(self.value(row,col))
                    except SourceError as error:
                        if not routing or col != self.columns[1]:
                            raise
                        self.gtin_reviews[row] = str(error)
                        raw.append(self.sheet.cell(row,col).value)
                values = [raw[col-1] if col else None for col in self.columns]
                for field, col in fallbacks.items():
                    if not text(values[field]):
                        values[field] = raw[col-1]
                for field in ((1,) if import_mode else (1,13)):
                    if self.columns[field]:
                        try:
                            cleaner = clean_gtin if routing and field == 1 else identifier
                            values[field] = cleaner(values[field], self.sheet.cell(row,self.columns[field]).number_format)
                        except ValueError as error:
                            if not routing or field != 1: raise
                            self.gtin_reviews[row] = str(error)
                if (routing and self.path.suffix.lower() == '.csv'
                        and re.fullmatch(r'[+-]?\d+(?:[.,]\d+)?[eE][+-]?\d+', text(values[1]))):
                    self.gtin_reviews[row] = 'CSV barcode uses scientific notation. Supply the full GTIN as text.'
                if values[1] is None:
                    values[1] = ''
                if example_gtin(values[1]):
                    self.warnings.append(f'{self.sheet.title}!{row}: ignored example GTIN 6221234567891.')
                    continue
                quantity = text(values[9])
                if not import_mode and quantity and re.search(r'[^\d\s.,+\-]', quantity):
                    split = re.fullmatch(r'\s*([+\-]?\d+(?:[.,]\d+)?)\s+(.+?)\s*', quantity)
                    if self.quantity_rule == 'number_then_unit' and split and (not text(values[10]) or normalized(values[10]) == normalized(split[2])):
                        values[9], values[10] = split[1], split[2]
                    else:
                        self.quantity_reviews[row] = dict(field='Net Content', original=raw[self.columns[9]-1], suggestion='', score=0, runner_up=0,
                                                         reason='Combined quantity/unit requires a confirmed number_then_unit parsing rule; conflicting units cannot be combined.')
                self.raw_rows[row] = raw
                self.products.append(Product(row, values))
        except Exception:
            self.close()
            raise

    def actual_rows(self, sheet, start, gtin_column=None):
        rows = []
        cached = self.cached[sheet.title]
        for cells in sheet.iter_rows(min_row=start):
            if gtin_column:
                cell = sheet.cell(cells[0].row, gtin_column)
                value = cached.cell(cell.row, cell.column).value if cell.data_type == 'f' else cell.value
                if example_gtin(value, cell.number_format):
                    self.warnings.append(f'{sheet.title}!{cell.row}: ignored example GTIN 6221234567891.')
                    continue
            if metadata_row([c.value for c in cells]):
                continue
            if any(text(cached.cell(c.row,c.column).value if c.data_type == 'f' else c.value) for c in cells):
                rows.append(cells[0].row)
            elif any(c.data_type == 'f' for c in cells):
                self.warnings.append(f'{sheet.title}!{cells[0].row}: ignored formula-only row without cached data.')
        return rows

    def value(self, row, col):
        cell = self.sheet.cell(row,col)
        value = self.values_sheet.cell(row,col).value if cell.data_type == 'f' else cell.value
        if cell.data_type == 'f' and value is None or cell.data_type == 'e':
            raise SourceError(f'{self.sheet.title}!{cell.coordinate}: Excel error or unavailable formula cache; recalculate and save source.')
        return replace_fractions(value)
