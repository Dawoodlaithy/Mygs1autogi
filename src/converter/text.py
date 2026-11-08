import re
import unicodedata
import math


def text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def trim(value):
    return " ".join(text(value).split())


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

