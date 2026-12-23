import re
import unicodedata
import math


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
    return trim(value).replace('×', '*').replace('x', '*')


def sentence_text(value):
    value = trim(value)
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


def clean_descriptions(values, family):
    values = clean_variants(values) if family == 'general' else list(values)
    for index in (3, 5, 7):
        values[index] = sentence_text(values[index]) if family == 'general' else trim(values[index])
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


def example_gtin(value, number_format='General'):
    """The designated template example is never a business product."""
    try:
        return clean_gtin(value, number_format) == '6221234567891'
    except ValueError:
        return False

