"""Shared filesystem validation for Browse and native file drops; no Tk imports."""
from dataclasses import dataclass, field
import os
from pathlib import Path

from .readers import EXTENSIONS as EXCEL_EXTENSIONS
EXCEL_FILETYPES = [('Excel and CSV files', ' '.join('*'+ext for ext in EXCEL_EXTENSIONS))]


@dataclass
class AttachmentSelection:
    added: list[Path] = field(default_factory=list)
    skipped: list[tuple[str, str, str]] = field(default_factory=list)


def path_key(path):
    # normcase folds case on Windows, including UNC paths. It preserves case on
    # case-sensitive platforms, where differently cased files can be distinct.
    return os.path.normcase(os.path.normpath(str(path)))


def validate_attachments(paths, existing=()):
    result = AttachmentSelection()
    seen = {path_key(p) for p in existing}
    for value in paths:
        try:
            path = Path(value)
            if path.name.startswith('~$'):
                result.skipped.append((str(value), 'temporary', 'Excel temporary file'))
                continue
            path = path.resolve(strict=True)
            if path.is_dir():
                result.skipped.append((str(path), 'folder', 'Folders cannot be attached; select individual Excel or CSV files'))
                continue
            if path.suffix.lower() not in EXCEL_EXTENSIONS:
                result.skipped.append((str(path), 'unsupported', 'Unsupported format; select .xlsx, .xlsm, .xls, .xlsb or .csv'))
                continue
            if not path.is_file():
                result.skipped.append((str(path), 'unavailable', 'Not a regular file'))
                continue
            if path_key(path) in seen:
                result.skipped.append((str(path), 'duplicate', 'Already attached'))
                continue
            # Opening, rather than os.access(), checks actual read access and
            # Windows file locks under the user's current credentials.
            with path.open('rb') as workbook:
                workbook.read(1)
            result.added.append(path)
            seen.add(path_key(path))
        except FileNotFoundError:
            result.skipped.append((str(value), 'missing', 'File does not exist or has moved'))
        except (OSError, RuntimeError, TypeError, ValueError) as error:
            result.skipped.append((str(value), 'unavailable', f'Cannot access file: {error}'))
    return result
