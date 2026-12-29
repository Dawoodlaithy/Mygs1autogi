"""Exact per-workbook duplicate grouping, independent of source issue routing."""
from collections import defaultdict
import unicodedata
import re

from .text import gtin_comparison_key

GTIN = "Duplicate GTIN"
ENGLISH = "Duplicate English Name"
ARABIC = "Duplicate Arabic Name"
_DUPLICATE_MESSAGES = {name.casefold() for name in ("Duplicate", GTIN, ENGLISH, ARABIC)}


def source_issues(message, exception=False):
    """Remove only exact duplicate labels, never substring matches.

    Exception-off and unfamiliar messages retain the established single-message
    grouping. Mixed messages are split only when a delimited component matches
    one of the explicit duplicate labels.
    """
    original = str(message).strip() if message is not None else ""
    if not original:
        return set()
    if not exception:
        return {original}
    parts = [part.strip() for part in re.split(r"[;,|\r\n+/&]|\band\b", original, flags=re.I) if part.strip()]
    recognized = lambda part: " ".join(part.split()).casefold() in _DUPLICATE_MESSAGES
    if any(recognized(part) for part in parts):
        return {part for part in parts if not recognized(part)}
    return {original}


def name_key(value, english=False):
    key = " ".join(unicodedata.normalize("NFC", value or "").split())
    return key.casefold() if english else key


def duplicate_groups(products, generated):
    """Return issue/group-size dictionaries keyed by original source row number."""
    groups = {issue: defaultdict(list) for issue in (GTIN, ENGLISH, ARABIC)}
    for product in products:
        values = generated[product.row]
        for issue, key in ((GTIN, gtin_comparison_key(values[0])), (ENGLISH, name_key(values[5], english=True)),
                           (ARABIC, name_key(values[6]))):
            if key:
                groups[issue][key].append(product.row)
    sizes = {product.row: {} for product in products}
    for issue, buckets in groups.items():
        for rows in buckets.values():
            if len(rows) > 1:
                for row in rows:
                    sizes[row][issue] = len(rows)
    return sizes
