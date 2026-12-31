"""Run-local Pharma decisions. Never write to the source workbook or reference."""
from collections import defaultdict
from pathlib import Path
from dataclasses import dataclass
from datetime import datetime
from rapidfuzz import fuzz, process
from openpyxl import Workbook

from .dropdowns import country_values
from .export import write_value
from .mapping import normalized
from .modes import pharma
from .text import text


def comparison(s):
    return ' '.join(s.casefold().split())


@dataclass
class Match:
    row: int
    gtin: str
    field: int
    part: int
    original: str
    category: str
    destination: str
    choices: tuple
    ranked: tuple
    reason: str

    @property
    def key(self):
        return (self.row, self.field, self.part)

    @property
    def label(self):
        return pharma.HEADERS[self.field]

    @property
    def group(self):
        return (self.field, self.original, self.category, self.destination)


def detect_fields(source, profile, mapper):
    configured = (profile or {}).get('pharma_columns', {})
    columns = {}
    detected = {}
    for name in pharma.EXTRA:
        matches = [c.column for c in source.sheet[source.header_row] if normalized(c.value)==normalized(name)]
        detected[name] = matches
        columns[name] = configured.get(name, matches[0] if len(matches)==1 else None)
    def layout(mapping):
        present = tuple(k for k in pharma.EXTRA if mapping.get(k))
        if present == pharma.EXTRA[2:]:
            return True
        if present == pharma.EXTRA:
            return False
        return None
    under = layout(columns)
    if under is None or any(len(v)>1 and k not in configured for k,v in detected.items()):
        if not mapper:
            raise ValueError('Confirm Pharma field mapping. Expected four under-registration or six registered fields.')
        columns = mapper(source.path, source, detected)
        if not columns or layout(columns) is None:
            raise ValueError('Incomplete Pharma mapping. Confirm four or six fields.')
        under = layout(columns)
    return under, dict(profile or {}, pharma_columns=columns)


def prepare(source, profile, options, cache):
    from .routing import (read_pharma_extras, destination, cached_configuration,
                          template_paths, ProjectPaths)
    routes = {p.row: destination(p.values[1]) for p in source.products if p.row not in source.gtin_reviews}
    if not routes:
        return read_pharma_extras(source, profile)
    labels = {normalized(c.value) for c in source.sheet[source.header_row]}
    if set(routes.values()) != {'GI'} or all(normalized(n) in labels for n in pharma.EXTRA[2:]):
        source.under_registration, profile = detect_fields(source, profile, options.pharma_mapper)
        source.drug_profile = profile
    extras = read_pharma_extras(source, profile)
    paths = template_paths(options, 'pharma')
    under = getattr(source, 'under_registration', False)
    if under:
        paths['MyGS1'] = ProjectPaths(options.root).reference / pharma.UNDER_FILE
    if 'MyGS1' in routes.values() and paths['MyGS1'] and Path(paths['MyGS1']).is_file():
        # Registered and under-registration templates have different field offsets.
        if pharma.template_width(paths['MyGS1']) != (20 if under else 22):
            raise ValueError('Selected Pharma template does not match the source registration type.')
    configs = {dest: cached_configuration(paths[dest], options, 'pharma', dest, cache)[0]
               for dest in set(routes.values())}
    registration = 'Under Registration' if under else 'Registered'
    source.matching_decisions = []
    source.pending_matches = defaultdict(set)
    products = {p.row:p for p in source.products}
    markets, pools, rankings = {}, {}, {}
    for types_only in (True, False):
        requests = []
        for row, dest in routes.items():
            options.checkpoint()
            config = configs[dest]
            if config.error:
                continue
            product = products[row]
            values = product.values
            category = text(extras[row][2])
            def add(field, raw, choices, reason, part=0, manual=False):
                value = text(raw)
                if not value:
                    if field not in (18,19):
                        return
                    manual = True
                pool_key = (dest, field, category if field==19 else '')
                if pool_key not in pools:
                    pools[pool_key] = tuple(sorted(set(choices)))
                pool = pools[pool_key]
                key = pool_key, value
                if key not in rankings:
                    rankings[key] = () if manual else tuple((label, round(score, 2))
                        for label,score,_ in process.extract(value, pool, processor=comparison,
                                                           scorer=fuzz.ratio, limit=5))
                requests.append(Match(row, text(values[1]), field, part, str(raw or ""), category,
                                      dest, pool, rankings[key], reason))
            if types_only:
                if dest != 'GI' and category not in config.drug_values:
                    add(18, extras[row][2], config.drug_values, 'Confirm product type before dosage review')
                continue
            if dest != 'GI' and category in config.drug_values:
                forms = config.drug_values[category]
                if text(extras[row][3]) not in forms:
                    add(19, extras[row][3], forms, 'Check route, strength, release and formulation')
            refs = config.references
            markets[row] = country_values(values[11], refs.country)
            for field, dropdown, parts in ((10,refs.unit,[values[10]]),(11,refs.country,markets[row]),
                                            (12,refs.gpc,[values[12]])):
                for part, raw in enumerate(parts):
                    result = refs.resolve_gpc(raw, optional=dest!='GI') if field==12 else dropdown.match(raw)
                    if result.status=='review' or result.method=='Fuzzy':
                        manual = field==12 and text(raw).split('.')[0].isdigit()
                        add(field, raw, (e.english for e in dropdown.entries if e.english),
                            result.reason or 'Confirm approximate match', part, manual)
        if not requests:
            continue
        decisions = (options.pharma_reviewer(source.path, registration, requests)
                     if options.pharma_reviewer else {})
        options.checkpoint()
        if decisions is None:
            raise ValueError('Pharma review cancelled.')
        for item in requests:
            selected = decisions.get(item.key)
            row, field, part = item.key
            if selected is not None and selected not in item.choices:
                raise ValueError('Selection is outside the active Pharma dropdown.')
            if selected is not None:
                if field >= 18:
                    extras[row][field-16] = selected
                elif field==11:
                    markets[row][part] = selected
                    products[row].values[field] = ','.join(markets[row])
                else:
                    products[row].values[field] = selected
            elif field < 18:
                source.pending_matches[row].add(item.label)
            score = round(fuzz.ratio(comparison(item.original), comparison(selected)),2) if selected else None
            source.matching_decisions.append({
                'Source':str(source.path), 'Sheet':source.sheet.title, 'Row':row, 'GTIN':item.gtin,
                'Registration':registration, 'Destination':item.destination, 'Product Type':item.category,
                'Reference':str(configs[item.destination].path),
                'Field':item.label, 'Original':item.original, 'Selected':selected, 'Similarity (%)':score,
                'Decision':'Approved' if selected else 'Unresolved', 'Review reason':item.reason,
                'Suggestions':' | '.join(f'{v} ({s}%)' for v,s in item.ranked),
                'Time':datetime.now().astimezone().isoformat(timespec='seconds')})
    return extras


def save_audit(run, ticket, decisions):
    if not decisions:
        return None
    book = Workbook()
    sheet = book.active
    sheet.title = 'Matching decisions'
    sheet.append(list(decisions[0]))
    for i, record in enumerate(decisions, 2):
        for j, value in enumerate(record.values(), 1):
            write_value(sheet.cell(i,j), value)
    sheet.freeze_panes = 'E2'
    sheet.auto_filter.ref = sheet.dimensions
    for c in sheet[1]:
        sheet.column_dimensions[c.column_letter].width = 45 if c.value in ('Original','Selected','Suggestions','Source') else 23
    target = run / f'Pharma_Matching_Audit_{ticket}.xlsx'
    book.save(target)
    book.close()
    return target
