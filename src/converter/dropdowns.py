"""Shared reference-value resolution; workflow adapters own validation and output."""
from dataclasses import dataclass, asdict
import re
import unicodedata
from rapidfuzz.fuzz import ratio
from .text import text, header_key, normalize
from .units import ALIASES as UNIT_ALIASES, scale
from .gpc import GPCMatcher


def key(value):
    value = unicodedata.normalize('NFKC', text(value)).casefold()
    value = re.sub('[\u0640\u064b-\u065f\u0670]', '', value)
    value = re.sub('[أإآٱ]', 'ا', value)
    return ' '.join(value.split())


ALIASES = {
    'unit': {**UNIT_ALIASES, 'pc':'piece', 'pece':'piece', 'قطعة':'piece', 'قطعه':'piece'},
    'country': {'السعودية':'Saudi Arabia', 'مصر':'Egypt', 'ksa':'Saudi Arabia',
                'dubai':'United Arab Emirates', 'dubar':'United Arab Emirates',
                'uae':'United Arab Emirates', 'الإمارات':'United Arab Emirates',
                'uk':'United Kingdom', 'usa':'United States', 'us':'United States',
                'بريطانيا':'United Kingdom', 'امريكا':'United States'},
    'gpc': {},
}


@dataclass(frozen=True)
class Entry:
    english: str
    arabic: str = ''
    code: str = ''


@dataclass
class Resolution:
    original: object
    english: str = ''
    arabic: str = ''
    code: str = ''
    method: str = 'Unresolved'
    score: float = 0
    margin: float = 0
    status: str = 'review'
    reason: str = ''
    suggestions: tuple = ()


def safe_fuzzy(source, candidate, kind):
    if re.findall(r'\d+', source) != re.findall(r'\d+', candidate):
        return False
    if kind == 'unit':
        def unit_scale(value):
            for arabic, english in (('ميكرو','micro'),('ميلي','milli'),('ملي','milli'),('كيلو','kilo'),('غرام','gram'),('جرام','gram'),('لتر','litre')):
                value = value.replace(arabic,english)
            return scale(value)
        return unit_scale(source) == unit_scale(candidate)
    if kind == 'gpc' and GPCMatcher.distinctions(source) != GPCMatcher.distinctions(candidate):
        return False
    # No subset/token-set matching: dropped qualifiers or replaced uses need review.
    left, right = re.findall(r'\w+', source), re.findall(r'\w+', candidate)
    return len(left) == len(right) and all(a == b or min(len(a),len(b)) >= 4 and ratio(a,b) >= 75 for a,b in zip(left,right))


class Dropdown:
    def __init__(self, entries, kind, minimum=90, lead=5, extra_aliases=()):
        if not 0 <= minimum <= 100 or not 0 <= lead <= 100:
            raise ValueError('Dropdown score/margin must be between 0 and 100.')
        self.entries = sorted(set(entries), key=lambda e:(e.english,e.arabic,e.code))
        self.kind, self.minimum, self.lead = kind, minimum, lead
        self.labels, self.cache = [], {}
        for entry in self.entries:
            self.labels.append((key(entry.english),entry,'Exact English'))
            if entry.arabic:
                self.labels.append((key(entry.arabic),entry,'Exact Arabic'))
            if entry.code:
                self.labels.append((key(entry.code),entry,'Alias'))
        for alias,target in ALIASES[kind].items():
            for entry in self.entries:
                if key(entry.english) == key(target):
                    self.labels.append((key(alias),entry,'Alias'))
        # Supplementary Arabic labels must already have been linked by verified code.
        for label,entry in extra_aliases:
            self.labels.append((key(label),entry,'Exact Arabic'))

    def match(self, value):
        norm = key(value)
        if norm not in self.cache:
            result = self._match(norm)
            # A reference may now outlive a single conversion.
            if len(self.cache) >= 8192:
                self.cache.clear()
            self.cache[norm] = result
            return Resolution(original=value, **result)
        return Resolution(original=value, **self.cache[norm])

    def _match(self, norm):
        if not norm:
            return dict(method='Blank',status='blank')
        ranked = {}
        for label,entry,method in self.labels:
            score = ratio(norm,label)
            identity = key(entry.english)
            if identity not in ranked or score > ranked[identity][0]:
                ranked[identity] = (score,entry,label)
        candidates = sorted(ranked.values(),key=lambda v:(-v[0],v[1].english))
        suggestions = tuple(dict(english=e.english,code=e.code,score=round(s,2)) for s,e,_ in candidates[:3])
        best,entry,label = candidates[0] if candidates else (0,None,'')
        second = candidates[1][0] if len(candidates)>1 else 0
        base = dict(score=best,margin=best-second,suggestions=suggestions)
        for method in ('Exact English','Exact Arabic','Alias'):
            exact = {e for label,e,m in self.labels if label == norm and m == method}
            if exact:
                if len(exact) != 1:
                    return dict(**base,reason='Conflicting reference mappings for exact label')
                accepted = next(iter(exact))
                # Never hide conflicting translations/codes behind the same English label.
                related = {e for e in self.entries if key(e.english) == key(accepted.english)}
                if len(related) != 1:
                    return dict(**base,reason='Conflicting reference entries for canonical English label')
                return dict(**base,english=accepted.english,arabic=accepted.arabic,code=accepted.code,method=method,status='accepted')
        reason = 'Similarity below minimum score'
        alias_target = {key(a):key(t) for a,t in ALIASES[self.kind].items()}.get(norm)
        if alias_target and not any(key(e.english)==alias_target for e in self.entries):
            reason = 'Approved alias target is absent from the configured unit table' if self.kind == 'unit' else 'Approved alias target absent from reference'
        elif len(norm) < 4:
            reason = 'Short abbreviations require an exact reference code or approved alias'
        elif best < self.minimum:
            pass
        elif best-second < self.lead or best == second:
            reason = 'Ambiguous match: insufficient margin over a different canonical entry'
        elif not safe_fuzzy(norm,label,self.kind):
            reason = 'Meaningful scale, category qualifier, country distinction or number differs'
        elif len({e for e in self.entries if key(e.english)==key(entry.english)}) != 1:
            reason = 'Conflicting reference entries for canonical English label'
        else:
            return dict(**base,english=entry.english,arabic=entry.arabic,code=entry.code,method='Fuzzy',status='accepted')
        return dict(**base,reason=reason)


HEADERS = {
    'unit': ({'unitofmeasureenglish'}, {'unitofmeasurearabic'}, {'unitofmeasurecode'}),
    'gpc': ({'gpcenglish'}, {'gpcarabic'}, {'gpccode'}),
    'country': ({'countrynameenaglish','countrynameenglish'}, {'countrynamearabic'}, {'countrycode','isocode','isoalpha2'}),
}


def read_table(book, kind):
    entries, provenance = [], []
    if book is None:
        return entries,provenance
    en_keys, ar_keys, code_keys = HEADERS[kind]
    for sheet in book:
        for index,row in enumerate(sheet.iter_rows(values_only=True),1):
            keys = [header_key(v) for v in row]
            en = next((i for i,k in enumerate(keys) if k in en_keys),None)
            if en is None:
                if index >= 30:
                    break
                continue
            ar = next((i for i,k in enumerate(keys) if k in ar_keys),None)
            code = next((i for i,k in enumerate(keys) if k in code_keys),None)
            records = list(sheet.iter_rows(min_row=index+1,values_only=True))
            # Inspected legacy country layout has an unlabeled third column of codes.
            if kind == 'country' and en == 0 and ar == 1 and len(row)>2 and row[2] is None:
                codes = [text(r[2]) for r in records if text(r[0])]
                if codes and all(re.fullmatch('[A-Z]{2}',v) for v in codes):
                    code = 2
            for r in records:
                if text(r[en]):
                    entries.append(Entry(text(r[en]),text(r[ar]) if ar is not None else '',text(r[code]) if code is not None else ''))
            provenance.append(dict(sheet=sheet.title,header_row=index,english_column=en+1,
                                   arabic_column=ar+1 if ar is not None else None,code_column=code+1 if code is not None else None,
                                   rows=len(records)))
            break
    return entries,provenance


class References:
    def __init__(self, book, matcher=None, units=None, supplemental=None, unit_minimum=90, unit_lead=5,
                 country_minimum=90, country_lead=5, gpc_minimum=90, gpc_lead=5):
        self.matcher, self.provenance = matcher, {}
        tables = {}
        for kind in HEADERS:
            tables[kind],self.provenance[kind] = read_table(book,kind)
        if not tables['unit'] and units:
            tables['unit'] = [Entry(en,ar or '') for en,ar in (units.entries.values() if hasattr(units,'entries') else units.items())]
        if not tables['gpc'] and matcher is not None:
            tables['gpc'] = [Entry(title,'',code) for code,title,_ in matcher.entries]
        extras = []
        supplemental_entries, evidence = read_table(supplemental,'gpc')
        self.provenance['supplemental_gpc'] = evidence
        by_code = {}
        for entry in tables['gpc']:
            by_code.setdefault(entry.code,[]).append(entry)
        for other in supplemental_entries:
            if other.arabic and matcher is not None and other.code in matcher.codes:
                for entry in by_code.get(other.code,[]):
                    extras.append((other.arabic,entry))
        self.unit = Dropdown(tables['unit'],'unit',unit_minimum,unit_lead)
        self.gpc = Dropdown(tables['gpc'],'gpc',matcher.minimum if matcher else gpc_minimum,matcher.lead if matcher else gpc_lead,extras)
        self.country = Dropdown(tables['country'],'country',country_minimum,country_lead)

    def resolve_gpc(self,value, optional=False):
        norm = text(value)
        if not norm:
            return Resolution(value,method='Blank',status='blank') if optional else Resolution(value,reason='Missing GPC value')
        if re.fullmatch(r'\d+(?:\.0+)?',norm):
            code = norm.split('.')[0]
            codes = self.matcher.codes if self.matcher else {e.code for e in self.gpc.entries if e.code}
            if code not in codes:
                return Resolution(value,reason='Unknown numeric GPC code; numeric codes are never fuzzy matched')
            titles = sorted({e.english for e in self.gpc.entries if e.code == code})
            if not titles and self.matcher:
                titles = sorted({title for c,title,_ in self.matcher.entries if c == code})
            if len(titles) != 1 and self.matcher is None:
                return Resolution(value,reason='Conflicting dropdown titles for GPC code')
            return Resolution(value,english=titles[0],code=code,method='Exact English',score=100,status='accepted')
        result = self.gpc.match(value)
        if result.status == 'accepted' and self.matcher is not None:
            codes = self.matcher.exact.get(normalize(result.english),set())
            if len(codes) == 1 and (not result.code or result.code in codes):
                result.code = next(iter(codes))
            else:
                result.status, result.reason = 'review','Canonical dropdown title/code is absent or conflicting in authoritative GPC lookup'
        return result

    def resolve(self, values, sheet, row, *, upload=False, gpc_representation='title'):
        records = []
        unit = self.unit.match(values[10])
        gpc = self.resolve_gpc(values[12],optional=upload)
        if upload and gpc_representation == 'code' and gpc.status == 'accepted' and not gpc.code:
            gpc.status, gpc.reason = 'review','Template expects a code but the accepted dropdown entry has no code'
        countries = [self.country.match(v) for v in country_values(values[11], self.country)]
        for field,results in [('Unit Of Measures',[unit]),('GPC',[gpc]),('Target Market',countries)]:
            for result in results:
                index = {'Unit Of Measures':10,'GPC':12,'Target Market':11}[field]
                records.append(dict(worksheet=sheet,row=row,field=field,source_value=values[index],**asdict(result)))
        mapped = list(values)
        if unit.status == 'accepted':
            mapped[10] = unit.english
        if all(c.status != 'review' for c in countries):
            mapped[11] = ','.join(dict.fromkeys(c.english for c in countries if c.english))
        if upload and gpc.status == 'accepted':
            mapped[12] = gpc.code if gpc_representation == 'code' else gpc.english
        return mapped,unit,gpc,records


def country_values(value, lookup):
    """Split market lists while preserving country names containing separators."""
    value = text(value)
    protected = {}
    labels = sorted({label for label, _, _ in lookup.labels
                     if re.search(r'[,;\u060c]|\band\b', label, re.IGNORECASE)}, key=len, reverse=True)
    for label in labels:
        token = f'COUNTRYPROTECTED{len(protected)}TOKEN'
        pattern = r'(?<!\w)' + re.escape(label).replace(r'\ ', r'\s+') + r'(?!\w)'
        value, count = re.subn(pattern, lambda match: token, value, flags=re.IGNORECASE)
        if count:
            protected[token] = label
    parts = re.split(r'[,;\u060c]|\band\b', value, flags=re.IGNORECASE)
    result = []
    for part in parts:
        part = part.strip()
        for token, label in protected.items():
            part = part.replace(token, label)
        if part:
            result.append(part)
    return result or ['']


def upload_gpc_representation(book, references, sheet_name='Barcodes', gpc_column=13):
    """Read the upload validation target; configured GPC fields default to titles."""
    from openpyxl.utils.cell import range_boundaries
    for validation in book[sheet_name].data_validations.dataValidation:
        if validation.type != 'list' or not any(r.min_col <= gpc_column <= r.max_col and r.max_row >= 6 for r in validation.sqref.ranges):
            continue
        formula = (validation.formula1 or '').lstrip('=')
        named = book[sheet_name].defined_names.get(formula) or book.defined_names.get(formula)
        if named:
            formula = named.attr_text
        if '!' not in formula:
            raise ValueError('Cannot determine whether the GPC dropdown expects titles or codes; configure its range explicitly.')
        sheet, area = formula.rsplit('!',1)
        column,_,last,_ = range_boundaries(area)
        for info in references.provenance['gpc']:
            if info['sheet'] == sheet.strip("'") and column == last:
                if column == info['english_column']:
                    return 'title'
                if column == info['code_column']:
                    return 'code'
        raise ValueError('GPC validation must reference a mapped English-title or code column.')
    return 'title'
