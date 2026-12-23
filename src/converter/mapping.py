"""Conservative field mapping. Product values never enter fuzzy header matching."""
from dataclasses import dataclass
from functools import lru_cache
import re
import unicodedata
from rapidfuzz.fuzz import ratio
from .config import SOURCE_HEADERS, ALIASES
from .text import example_gtin


class MappingError(ValueError):
    pass


def normalized(value):
    return _normalized_text("" if value is None else str(value))


@lru_cache(maxsize=8192)
def _normalized_text(value):
    return " ".join(re.sub(r"[^\w\s]+|_+", " ", unicodedata.normalize("NFC", value)).casefold().split())


APPROVED = {i: {normalized(v) for v in aliases} for i, aliases in enumerate(ALIASES)}
APPROVED[0] = {normalized(v) for v in ("Enter Data Below:", "issues_margin", "issue_margin")}
APPROVED[3].add("trade name english")
APPROVED[4].add("trade name arabic")
ARABIC_ALIASES = {
    1: ('باركود', 'الباركود', 'رقم الباركود', 'رقم الصنف العالمي'),
    3: ('اسم العلامة التجارية بالانجليزية', 'اسم العلامة التجارية بالإنجليزية', 'العلامة التجارية انجليزي'),
    4: ('اسم العلامة التجارية بالعربية', 'العلامة التجارية عربي'),
    5: ('الاسم الوظيفي بالانجليزية', 'الاسم الوظيفي بالإنجليزية'),
    6: ('الاسم الوظيفي بالعربية',),
    7: ('المتغير بالانجليزية', 'النوع بالانجليزية'),
    8: ('المتغير بالعربية', 'النوع بالعربية'),
    9: ('صافي المحتوى', 'المحتوى الصافي'),
    10: ('وحدة القياس',), 11: ('السوق المستهدف', 'بلد المنشأ'),
    12: ('كود التصنيف',), 13: ('رقم المنتج',), 14: ('رابط الصورة',),
    15: ('حالة المنتج',),
}
for field, aliases in ARABIC_ALIASES.items():
    APPROVED[field].update(normalized(v) for v in aliases)



def semantic(value):
    families, language = _semantic_text(normalized(value))
    return set(families), language


@lru_cache(maxsize=2048)
def _semantic_text(value):
    words = value.split()
    def has(*tokens):
        return any(w == t or len(w) >= 5 and ratio(w, t) >= 85 for w in words for t in tokens)
    arabic, english = has("arabic", "ar"), has("english", "en")
    language = "mixed" if arabic and english else "ar" if arabic else "en" if english else None
    families = set()
    for family, tokens in {"brand": ("brand", "trade"), "function": ("functional", "function"),
                          "variant": ("variant",), "quantity": ("net", "content"),
                          "unit": ("unit", "units", "measure", "measures"),
                          "barcode": ("barcode", "gtin"), "sku": ("sku",),
                          "market": ("market",), "gpc": ("gpc", "category"),
                          "image": ("image", "url"), "status": ("status",),
                          "type": ("type",), "issues": ("issues", "margin")}.items():
        if has(*tokens):
            families.add(family)
    return frozenset(families), language


@dataclass
class HeaderMap:
    row: int
    columns: dict
    details: dict
    problems: dict


def map_row(values, row=1, minimum=95, lead=5):
    if not 0 <= minimum <= 100 or not 0 <= lead <= 100:
        raise MappingError("Header score and margin must be between 0 and 100.")
    values = list(values)
    columns, details, problems = {}, {}, {}
    # Resolve all exacts and aliases before considering any fuzzy assignments.
    for field, label in enumerate(SOURCE_HEADERS):
        exact = [c for c, v in enumerate(values, 1) if normalized(v) == normalized(label)]
        aliases = [c for c, v in enumerate(values, 1) if normalized(v) in APPROVED[field]]
        candidates = exact or aliases
        if len(candidates) > 1:
            problems[field] = f"ambiguous {label}: columns {candidates}"
        elif candidates:
            columns[field] = candidates[0]
            details[label] = {"column": candidates[0], "source_header": str(values[candidates[0]-1]),
                              "method": "exact" if exact else "alias", "score": 100, "runner_up": 0}
    used = set(columns.values())
    for field, label in enumerate(SOURCE_HEADERS):
        if field in columns or field in problems:
            continue
        family, language = semantic(label)
        ranked = []
        for col, value in enumerate(values, 1):
            if col in used or not value or semantic(value) != (family, language):
                continue
            ranked.append((ratio(normalized(value), normalized(label)), col))
        ranked.sort(reverse=True)
        score, col = ranked[0] if ranked else (0, None)
        second = ranked[1][0] if len(ranked) > 1 else 0
        if score >= minimum and score > second and score-second >= lead:
            columns[field] = col
            details[label] = {"column": col, "source_header": str(values[col-1]), "method": "fuzzy",
                              "score": score, "runner_up": second}
        elif ranked:
            problems[field] = f"unresolved {label}: best={score:.2f}, runner-up={second:.2f}; review header spelling/ambiguity"
    if len(set(columns.values())) != len(columns):
        raise MappingError("Ambiguous source mapping: one column would supply multiple fields.")
    return HeaderMap(row, columns, details, problems)


def detect(sheet, required=(), minimum=95, lead=5, strict=True):
    candidates = []
    for row in sheet.iter_rows():
        mapped = map_row([c.value for c in row], row[0].row, minimum, lead)
        if len(mapped.columns) >= 5:
            candidates.append(mapped)
    if not candidates:
        raise MappingError(f"{sheet.title}: cannot identify product headers; header mapping requires review.")
    best = max(candidates, key=lambda m: (len(m.columns), -m.row))
    errors = [best.problems[i] for i in best.problems]
    errors += [f"unresolved required header {SOURCE_HEADERS[i]}" for i in required if i not in best.columns and i not in best.problems]
    if errors and strict:
        raise MappingError(f"{sheet.title}!row {best.row}: " + "; ".join(errors))
    return best


_METADATA_ANCHORS = {normalized(v) for v in (
    '\u0631\u0642\u0645 \u0627\u0644\u0628\u0627\u0631\u0643\u0648\u062f \u0627\u0644\u062e\u0627\u0635 \u0628\u0627\u0644\u0645\u0646\u062a\u062c / \u0627\u0644\u0635\u0646\u0641',
    '\u0644\u0627\u0628\u062f \u0623\u0646 \u064a\u0643\u0648\u0646 \u0623\u0631\u0642\u0627\u0645 \u0641\u0642\u0637',
    'The brand name of the product that appears on the consumer package',
)}
_METADATA_DETAILS = _METADATA_ANCHORS | {normalized(v) for v in (
    'GTIN \u0646\u0648\u0639 \u0627\u0644\u0631\u0642\u0645', 'Product type', 'Variable product information',
    'active/inactive', '\u064a\u0642\u0628\u0644 \u0623\u0631\u0642\u0627\u0645 \u0648\u062d\u0631\u0641',
    '\u0644\u0627\u0628\u062f \u0627\u0646 \u064a\u0643\u0648\u0646 \u0628\u0627\u0644\u0644\u063a\u0629 \u0627\u0644\u0625\u0646\u062c\u0644\u064a\u0632\u064a\u0647 \u0641\u0642\u0637',
    '\u064a\u062c\u0628 \u0623\u0646 \u064a\u0643\u0648\u0646 GTIN \u0623\u0648 GLN',
)}


def metadata_row(values):
    marker = normalized(values[0]).rstrip(':?') if values else ''
    contents = [normalized(value) for value in values]
    content_metadata = any(value in _METADATA_ANCHORS for value in contents) and sum(
        value in _METADATA_DETAILS for value in contents) >= 2
    return (content_metadata or marker in {'field description', 'field descriptions', 'description', 'remarks', 'remark',
                       'mandatory', 'mandatory field', 'examples', 'example', 'instructions', 'instruction',
                       'enter data below', 'technical', 'data type', 'field type', 'template placeholder',
                       'sample', 'sample data'}
            or sum(normalized(v) in {'yes', 'no', 'mandatory', 'optional'} for v in values) >= 3)


def data_start(sheet, mapping):
    # No fixed template offset: the first product may immediately follow the
    # mandatory instructions, or occur after arbitrarily many metadata rows.
    start = mapping.row + 1
    while start <= sheet.max_row:
        values = [c.value for c in sheet[start]]
        if (not any(v is not None and str(v).strip() for v in values) or metadata_row(values)
                or (mapping.columns.get(1) and example_gtin(values[mapping.columns[1] - 1])
                    and start > mapping.row + 1
                    and metadata_row([cell.value for cell in sheet[start - 1]]))):
            start += 1
        else:
            break
    return start

