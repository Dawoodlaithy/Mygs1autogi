"""Safe output components and exclusively reserved per-source run folders."""
from datetime import datetime
import hashlib
from pathlib import Path
import re


def require_ticket(ticket_id):
    if not isinstance(ticket_id, str) or not ticket_id.strip():
        raise ValueError("Ticket ID is required. Enter a nonblank Ticket ID before Run (batch: --ticket-id).")
    return ticket_id


def filename_component(value, fallback="Issue", maximum=64):
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value).strip().rstrip(". ")
    if not safe or safe in {".", ".."}:
        safe = fallback
    if re.fullmatch(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", safe, flags=re.I):
        safe = "_" + safe
    if len(safe) > maximum:
        digest = hashlib.sha256(value.encode("utf-8")).hexdigest()[:8]
        safe = safe[:maximum - 9].rstrip(". ") + "_" + digest
    return safe


def create_run_folder(output_root, ticket_id, source_stem):
    require_ticket(ticket_id)
    parent = Path(output_root) / filename_component(ticket_id, "Ticket", 40)
    parent.mkdir(parents=True, exist_ok=True)
    base = filename_component(source_stem, "Source", 40) + "_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate, attempt = parent / base, 1
    while True:
        try:
            candidate.mkdir()
            return candidate
        except FileExistsError:
            attempt += 1
            candidate = parent / f"{base}_{attempt}"


def organize_result(result, output_root, now=None):
    """Move an exclusively owned run directory atomically; update paths afterward."""
    if getattr(result, '_organized', False):
        return result.run_dir
    root = Path(output_root).resolve()
    old = Path(result.run_dir).resolve()
    if not old.is_relative_to(root) or old == root or not old.is_dir():
        raise ValueError('Completed run folder is unavailable or outside Output.')
    owned = list(result.outputs.values()) + list(result.issue_files.values())
    if result.identical_duplicate_file:
        owned.append(result.identical_duplicate_file)
    owned += [p for p in (result.output, result.audit_path, getattr(result, "matching_audit", None)) if p]
    if not owned or any(not Path(p).resolve().is_relative_to(old) for p in owned):
        raise ValueError('No completed outputs or invalid run file ownership.')
    owned_files = {Path(p).resolve() for p in owned}
    actual_files = {p.resolve() for p in old.rglob('*') if p.is_file()}
    if not actual_files or not owned_files.issubset(actual_files):
        raise ValueError('Completed output files are missing; no files were moved.')
    if actual_files - owned_files:
        raise ValueError('Run folder contains unrelated files; no files were moved.')
    parent = root / (now or datetime.now()).strftime('%Y%m%d') / filename_component(result.ticket_id, 'Ticket', 40)
    parent.mkdir(parents=True, exist_ok=True)
    target, attempt = parent / old.name, 1
    while target.exists():
        attempt += 1
        target = parent / f'{old.name}_{attempt}'
    old.rename(target)
    def relocated(path):
        return target / Path(path).resolve().relative_to(old) if path else None
    result.output = relocated(result.output)
    result.audit_path = relocated(result.audit_path)
    if getattr(result, "matching_audit", None):
        result.matching_audit = relocated(result.matching_audit)
    result.outputs = {k: relocated(v) for k, v in result.outputs.items()}
    result.issue_files = {k: relocated(v) for k, v in result.issue_files.items()}
    if result.identical_duplicate_file:
        result.identical_duplicate_file = relocated(result.identical_duplicate_file)
    result.run_dir = target
    result._organized = True
    return target
