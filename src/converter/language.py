"""Conservative language corrections; original cells remain in the source audit."""
import re
from .text import text

LANGUAGE_ISSUE = 'English Character in Arabic Data'


def script(value):
    letters = [c for c in text(value) if c.isalpha()]
    if not letters:
        return 'neutral'
    if all('\u0600' <= c <= '\u06ff' for c in letters):
        return 'ar'
    if all(c.isascii() for c in letters):
        return 'en'
    return 'mixed'


def correct(values):
    values = list(values)
    for i in (4, 6, 8):
        if isinstance(values[i], str):
            values[i] = values[i].replace('\u00d7', '*')
    en, ar = script(values[3]), script(values[4])
    review = False
    if en == 'ar' and ar == 'en':
        values[3], values[4] = values[4], values[3]
    elif en == 'ar' and not text(values[4]):
        values[4], values[3] = values[3], ''
    elif ar == 'en' and not text(values[3]):
        values[3], values[4] = values[4], ''
    elif en in ('ar', 'mixed') or ar in ('en', 'mixed'):
        review = True
    for i in (4, 6, 8):
        if isinstance(values[i], str):
            values[i] = values[i].replace('\u00d7', '*')
    return values, review


def english_fields(values, labels):
    return [label for value, label in zip(values, labels)
            if ('arabic' in label.casefold() or label.endswith('_ar'))
            and re.search('[A-Za-z]', text(value))]
