"""Conservative language corrections; original cells remain in the source audit."""
import re
from .text import text, arabic_text

LANGUAGE_ISSUE = 'Eng Charc in Arab Data'

FIELD_ISSUES = {
    'brand name arabic': 'Eng Charc in Brnd Arab',
    'brand name ar': 'Eng Charc in Brnd Arab',
    'trade name arabic': 'Eng Charc in Brnd Arab',
    'functional name arabic': 'Eng Charc in Func Arab',
    'variant arabic': 'Eng Charc in Vrnt Arab',
    'variant name arabic': 'Eng Charc in Vrnt Arab',
    'pack info arabic': 'Eng Charc in Pack Arab',
    'net content arabic': 'Eng Charc in NetCnt Arab',
    'arabic name': 'Eng Charc in Name Arab',
}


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
            values[i] = arabic_text(values[i])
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
            values[i] = arabic_text(values[i])
    return values, review


def english_fields(values, labels):
    return [label for value, label in zip(values, labels)
            if ('arabic' in label.casefold() or label.endswith('_ar'))
            and re.search('[A-Za-z]', text(value))]


def english_issues(values, labels, *, ignore=()):
    """Short export labels with field names and offending text kept in details."""
    affected = set(english_fields(values, labels)) - set(ignore)
    findings = {}
    for value, label in zip(values, labels):
        if label not in affected:
            continue
        key = ' '.join(label.casefold().replace('_', ' ').split())
        issue = FIELD_ISSUES.get(key, LANGUAGE_ISSUE)
        words = list(dict.fromkeys(re.findall('[A-Za-z]+', text(value))))
        findings.setdefault(issue, []).append(f'English letters in {label}: ' + ', '.join(words))
    return {issue: '; '.join(messages) for issue, messages in findings.items()}
