"""Shared GI company-list validation and precedence."""
import re
from pathlib import Path


def company_ids(value):
    value = str(value or '').strip()
    if not value:
        return ''
    parts = [part.strip() for part in value.split(',')]
    if not all(re.fullmatch(r'[0-9]+', part) for part in parts):
        raise ValueError('Enter numeric Company IDs separated by commas, for example 32276,19082912. Empty IDs and letters are not allowed.')
    return ','.join(dict.fromkeys(parts))


def select_company_ids(path, default=None, per_file=None):
    path = Path(path).resolve()
    overrides = {Path(key).resolve(): value for key, value in (per_file or {}).items()}
    value = overrides.get(path)
    if value is None or not str(value).strip():
        value = default
    if value is None or not str(value).strip():
        value = path.stem if re.fullmatch(r'[0-9]+', path.stem) else ''
    return company_ids(value)
