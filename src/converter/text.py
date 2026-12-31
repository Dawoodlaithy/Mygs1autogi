import re
import unicodedata
import math
from rapidfuzz.distance import Levenshtein
from rapidfuzz.fuzz import ratio


# Unicode vulgar fractions have exact rational compatibility decompositions.
_FRACTIONS = {
    chr(code): unicodedata.normalize('NFKC', chr(code)).replace('\u2044', '/')
    for code in (*range(0x00BC, 0x00BF), *range(0x2150, 0x215F), 0x2189)
}
_FRACTION_PATTERN = re.compile('[' + ''.join(_FRACTIONS) + ']')


def replace_fractions(value):
    """Replace fraction symbols and em dashes while preserving numeric types."""
    if not isinstance(value, str):
        return value
    def replacement(match):
        # Separate the whole part from a following fraction symbol.
        prefix = ' ' if match.start() and value[match.start() - 1].isdigit() else ''
        return prefix + _FRACTIONS[match[0]]
    return _FRACTION_PATTERN.sub(replacement, value).replace('\u2044', '/').replace('\u2014', '-')


def text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def trim(value):
    return " ".join(text(value).split())


def arabic_text(value):
    return trim(trim(value).replace('×', '*').replace('x', '*').replace('&', ' \u0648 '))


_ARABIC_LETTER_NAMES = dict(zip('ABCDEFGHIJKLMNOPQRSTUVWXYZ', (
    '\u0625\u064a', '\u0628\u064a', '\u0633\u064a', '\u062f\u064a', '\u0625\u064a', '\u0625\u0641',
    '\u062c\u064a', '\u0625\u062a\u0634', '\u0622\u064a', '\u062c\u0627\u064a', '\u0643\u064a',
    '\u0625\u0644', '\u0625\u0645', '\u0625\u0646', '\u0623\u0648', '\u0628\u064a', '\u0643\u064a\u0648',
    '\u0622\u0631', '\u0625\u0633', '\u062a\u064a', '\u064a\u0648', '\u0641\u064a', '\u062f\u0628\u0644\u064a\u0648',
    '\u0625\u0643\u0633', '\u0648\u0627\u064a', '\u0632\u064a'
)))


def pack_arabic_text(value):
    """Spell Latin letters by name, exclusively for Pharma Pack Info Arabic."""
    if not isinstance(value, str):
        return value
    value = trim(value).replace('\u00d7', '*').replace('&', ' \u0648 ')
    # Retain the established multiplication cleanup for numeric dimensions.
    value = re.sub(r'(?<=\d)\s*[xX]\s*(?=\d)', '*', value)
    return trim(re.sub(r'[A-Za-z]+', lambda match: ' '.join(_ARABIC_LETTER_NAMES[c.upper()] for c in match[0]), value))


def sentence_text(value, *, lowercase=False):
    value = trim(value)
    if lowercase:
        value = value.lower()
    return re.sub(r'(^|[.!?]\s+)([^\W\d_])',
                  lambda match: match[1] + match[2].upper(), value)


def _description_key(value):
    value = unicodedata.normalize('NFKC', value).casefold()
    value = value.translate(str.maketrans({'\u0649': '\u064a', '\u0629': '\u0647',
                                         '\u0623': '\u0627', '\u0625': '\u0627', '\u0622': '\u0627'}))
    return ''.join(c for c in value if not unicodedata.combining(c) and c != '\u0640')


def clean_variant(variant, brand, function):
    """Remove whole brand/function phrases from a variant, retaining specifications."""
    if not isinstance(variant, str):
        return variant
    token_pattern = r'[^\W_](?:[^\W_]|[\u064b-\u065f\u0670])*'
    phrases = []
    for phrase in (brand, function):
        tokens = [_description_key(m[0]) for m in re.finditer(token_pattern, text(phrase))]
        if tokens:
            phrases.append(tokens)
    spans = []
    tokens = list(re.finditer(token_pattern, variant))
    keys = [_description_key(m[0]) for m in tokens]
    for phrase in phrases:
        for i in range(len(tokens) - len(phrase) + 1):
            if keys[i:i + len(phrase)] == phrase:
                start, end = tokens[i].start(), tokens[i + len(phrase) - 1].end()
                # A comma directly after a removed phrase belongs to that phrase.
                if end < len(variant) and variant[end] in ',\u060c':
                    end += 1
                spans.append((start, end))
    if not spans:
        return variant
    chars = list(variant)
    for start, end in spans:
        chars[start:end] = ' ' * (end - start)
    return trim(''.join(chars)).strip(' ,;:-\u060c\u2013\u2014')


def clean_variants(values):
    values = list(values)
    values[7] = clean_variant(values[7], values[3], values[5])
    values[8] = clean_variant(values[8], values[4], values[6])
    return values


_PACKAGING_TERMS = frozenset(_description_key(term) for term in (
    'vial', 'vials', 'ampoule', 'ampoules', 'ampule', 'ampules',
    'blister', 'blisters', 'syringe', 'syringes', 'bottle', 'bottles',
    'فيال', 'فيالات', 'أمبول', 'أمبولات', 'قارورة', 'قوارير', 'زجاجة', 'زجاجات',
))


def remove_brand_phrase(value, brand):
    """Remove exact brands and one-character typos; flag less certain matches."""
    if not isinstance(value, str):
        return value, False
    pattern = r'[^\W_](?:[^\W_]|[\u064b-\u065f\u0670])*'
    brand_tokens = [_description_key(m[0]) for m in re.finditer(pattern, text(brand))]
    tokens = list(re.finditer(pattern, value))
    if not brand_tokens:
        return value, False
    target = ' '.join(brand_tokens)
    spans, uncertain = [], False
    for i in range(len(tokens) - len(brand_tokens) + 1):
        window = tokens[i:i + len(brand_tokens)]
        keys = [_description_key(m[0]) for m in window]
        candidate = ' '.join(keys)
        exact = keys == brand_tokens
        # Packaging words can resemble a brand (فيال / فياليف). Keep exact matches.
        if not exact and candidate in _PACKAGING_TERMS:
            continue
        same_numbers = re.findall(r'\d+', candidate) == re.findall(r'\d+', target)
        similar = (len(target.replace(' ', '')) >= 6 and same_numbers
                   and all(a[:2] == b[:2] for a, b in zip(keys, brand_tokens)))
        distance = Levenshtein.distance(candidate, target)
        fuzzy = similar and distance == 1 and ratio(candidate, target) >= 90
        if exact or fuzzy:
            start, end = window[0].start(), window[-1].end()
            if end < len(value) and value[end] in ',\u060c':
                end += 1
            spans.append((start, end))
        elif similar and distance <= 2 and ratio(candidate, target) >= 80:
            uncertain = True
    if not spans:
        return value, uncertain
    chars = list(value)
    for start, end in spans:
        chars[start:end] = ' ' * (end - start)
    return trim(''.join(chars)).strip(' ,;:-\u060c\u2013\u2014'), uncertain


def clean_general_brand_fields(values):
    values = list(values)
    for brand, function, variant in ((3, 5, 7), (4, 6, 8)):
        original_function = values[function]
        values[function], _ = remove_brand_phrase(values[function], values[brand])
        values[variant], _ = remove_brand_phrase(values[variant], values[brand])
        values[variant] = clean_variant(values[variant], '', original_function)
    return clean_variants(values)


def brand_function_review(values):
    return any(remove_brand_phrase(values[field], values[brand])[1]
               for brand, fields in ((3, (5, 7)), (4, (6, 8))) for field in fields)


def clean_descriptions(values, family, *, clean_function_brand=True, lowercase=False):
    if family == 'general':
        values = clean_general_brand_fields(values) if clean_function_brand else clean_variants(values)
    else:
        values = list(values)
    for index in (3, 5, 7):
        values[index] = sentence_text(values[index], lowercase=lowercase) if family == 'general' else trim(values[index])
    for index in (4, 6, 8):
        values[index] = arabic_text(values[index])
    return values


def normalize(value):
    return trim(unicodedata.normalize("NFKC", text(value))).casefold()


def header_key(value):
    return re.sub(r"[^a-z0-9]", "", normalize(value))


def proper(value):
    # Excel PROPER capitalizes after nonletters (including digits/apostrophes).
    return trim(value).title()


def identifier(value, number_format="General"):
    result = text(value)
    if isinstance(value, str) and re.fullmatch(r"[0-9]+\.0+", result):
        result = result.split(".")[0]
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        section = number_format.split(";")[0]
        if re.fullmatch(r"0+", section) and result.isdigit():
            result = result.zfill(len(section))
    return result


def clean_gtin(value, number_format='General'):
    """Clean an identifier without parsing text as a number or changing its prefix."""
    if value is None:
        return ''
    if isinstance(value, bool) or not isinstance(value, (str, int, float)):
        raise ValueError('GTIN is not a readable text or numeric identifier')
    if isinstance(value, float) and (not math.isfinite(value) or not value.is_integer() or abs(value)>2**53):
        raise ValueError('GTIN numeric value cannot be read reliably; supply the identifier as text')
    return identifier(value, number_format)


def gtin_comparison_key(value):
    """Compare cleaned GTINs without changing the original export value."""
    value = text(value)
    return value.zfill(14) if value.isdigit() else value


def example_gtin(value, number_format='General'):
    """The designated template example is never a business product."""
    try:
        return clean_gtin(value, number_format) == '6221234567891'
    except ValueError:
        return False

