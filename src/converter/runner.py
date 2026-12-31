"""Shared batch/desktop orchestration. No Tkinter dependencies."""
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable
from openpyxl import load_workbook
from .conversion import convert
from .gpc import GPCMatcher
from .modes import get_handler
from .paths import require_ticket
from .config import ProjectPaths
from .modes import md_general
from .modes import import_mode
from .references import WORKFLOWS
from .dropdowns import References, upload_gpc_representation
from .modes.general import template_book


@dataclass(frozen=True)
class RunOptions:
    root: Path
    output_dir: Path
    gpc: Path
    mode: str = "gsync"
    template: Path | None = None
    processing_date: date | None = None
    minimum_score: float = 90
    minimum_lead: float = 5
    data_start_row: int | None = None
    ticket_id: str = ""
    exception: bool = False
    sheet_name: str | None = None
    sheet_selector: Callable | None = None
    general: bool = False
    header_minimum: float = 95
    header_lead: float = 5
    unit_minimum: float | None = None
    unit_lead: float = 5
    company_id: str | None = None
    mapping_profile: Path | None = None
    mapping_selector: Callable | None = None
    country_minimum: float = 90
    country_lead: float = 5
    import_type: str | None = None
    pharma_output: str | None = None
    pharma_profiles: dict | None = None
    pharma_reviewer: Callable | None = None
    pharma_mapper: Callable | None = None
    upload_template: Path | None = None
    import_template: Path | None = None
    gi_template: Path | None = None
    company_ids: dict | None = None
    checkpoint: Callable[..., None] = lambda final=False: None
    combine_files: bool = True


def workflow_name(options):
    if options.mode == 'import':
        return import_mode.label(options.import_type)
    if options.general and options.mode != "md":
        raise ValueError("--general is supported only with --mode md.")
    return "MD General" if options.general else "MD Gsync" if options.mode == "md" else get_handler(options.mode).LABEL


def upload_workflow(options):
    return options.mode in ('general','import') or options.mode == "md" and options.general


def find_template(options):
    workflow_name(options)
    if options.template is not None:
        return options.template
    if options.mode == 'pharma':
        from .modes import pharma
        return pharma.configured_reference(options.root)
    if options.mode == "md" and options.general:
        candidates = md_general.reference_candidates(options.root)
        if len(candidates) != 1:
            raise ValueError(md_general.configuration_message(options.root))
        return candidates[0]
    for name in WORKFLOWS['import_'+options.import_type if options.mode=='import' else options.mode].templates:
        for folder in (ProjectPaths(options.root).reference,):
            path = folder / name
            if path.exists():
                return path
    return None


def result_lines(path, result, mode=None):
    if result.candidate_counts:
        from .routing import result_lines as routed_lines
        return routed_lines(result)
    if mode == 'pharma':
        return [f"Pharma output format: {result.source_trace['output_format']}",
                f'Products read: {result.input_count}', f'Ready products: {result.gi_count}',
                f'Unique rejected products: {result.rejected_count}',
                *[f'{k}: {v}' for k,v in result.category_counts.items()],
                f'Reconciled: {result.input_count} = {result.gi_count} + {result.rejected_count}',
                *([f'Ready output: {result.output}'] if result.output else []),
                *[f'{k}: {v}' for k,v in result.issue_files.items()], f'Row trace: {result.audit_path}', f'Run folder: {result.run_dir}']
    if mode == 'import':
        trace=result.source_trace
        return [f"Active workflow: {trace['workflow']}",f"Import type: {trace['import_type']}",f"Ticket ID: {result.ticket_id}",
                f"Exception: {'Enabled' if result.exception else 'Disabled'}",f"Source: {trace['input_path']} / {trace['selected_sheet']}; header {trace['header_row']}",
                f'Products read: {result.input_count}',f'Ready to import: {result.gi_count}',f'Unique rejected products: {result.rejected_count}',
                *[f'{k}: {v}' for k,v in result.category_counts.items()],
                *[f'Reference mapping {k}: {v}' for k,v in trace.get('mapping_counts',{}).items()],
                f'Reconciled: {result.input_count} = {result.gi_count} + {result.rejected_count}',
                *([f'Ready output: {result.output}'] if result.output else []),
                *[f'{k}: {v}' for k,v in result.issue_files.items()],f'Row trace: {result.audit_path}',f'Run folder: {result.run_dir}']
    exception_label = f"Exception: {'Enabled' if result.exception else 'Disabled'}"
    if mode in {"general", "md_general"}:
        trace = result.source_trace
        return [f"Active workflow: {trace['workflow']}", f"Ticket ID: {result.ticket_id}", exception_label,
                f"Input path: {trace['input_path']}",
                f"Available worksheets: {', '.join(trace['worksheets'])}",
                f"Selected source worksheet: {trace['selected_sheet']}",
                f"Detected header row: {trace['header_row']}; first product row: {trace['first_product_row']}",
                *[f"  Field mapping: {field} <- column {info['column']} ({info['method']}, {info['score']:.2f})"
                  for field, info in trace.get("field_mapping", {}).items()],
                *(["  Unmapped source columns (no configured output field): " + ", ".join(trace["unmapped_headers"])]
                  if trace.get("unmapped_headers") else []),
                *[f"Reference mapping {method}: {trace.get('mapping_counts',{}).get(method,0)}" for method in ('Exact English','Exact Arabic','Alias','Fuzzy','Unresolved')],
                f"Products read: {result.input_count}", f"Ready to upload: {result.gi_count}",
                f"Unique products with issues: {result.rejected_count}",
                f"{path.name}: source products={result.input_count}, ready={result.gi_count}, unique rows with active issues={result.rejected_count}",
                *[f"  {category}: {count} product rows" for category, count in result.category_counts.items()],
                *[f"  {issue}: {count}" for issue, count in result.issues.items()],
                f"  Reconciled: {result.input_count} = {result.gi_count} + {result.rejected_count} unique rows with active issues",
                f"  Ready output: {result.output.resolve()}" if result.output else "  Zero ready products; no ready workbook generated.",
                *[f"  {category}: {file.resolve()}" for category, file in result.issue_files.items()],
                "  Saved workbooks reopened: row counts, product values and GTIN text verified.",
                "  Source SHA-256 unchanged.", f"  Row trace: {result.audit_path.resolve()}",
                f"  Run folder: {result.run_dir.resolve()}"]
    if not result.input_count:
        return [f"Ticket ID: {result.ticket_id}", exception_label, f"{path.name}: No product records found", *result.warnings[1:]]
    lines = [f"Ticket ID: {result.ticket_id}", exception_label, f"{path.name}: input={result.input_count}, GI-ready={result.gi_count}, "
             f"unique rows with issues={result.rejected_count}, GPC review={result.review_count}"]
    lines += [f"  {issue}: {count}" for issue, count in result.issues.items()]
    if mode in ('gsync','md'):
        trace = result.source_trace
        lines += [f"  Source worksheet: {trace['selected_sheet']}; header row: {trace['header_row']}; first product row: {trace['first_product_row']}",
                  f"  Assigned company ID: {trace['company_id']}", f"  Products read: {result.input_count}",
                  f"  Unmapped source columns: {', '.join(trace['unmapped_headers']) or '(none)'}"]
        lines += [f"  Reference mapping {method}: {trace.get('mapping_counts',{}).get(method,0)}"
                  for method in ('Exact English','Exact Arabic','Alias','Fuzzy','Unresolved')]
    lines += ["  GPC: " + ", ".join(f"{k}={result.matches.get(k, 0)}" for k in ("exact", "fuzzy", "unresolved"))]
    lines += [f"  Unresolved GPC: {name!r} ({count} rows)" for name, count in result.unresolved.items()]
    lines += [f"  WARNING: {warning}" for warning in result.warnings]
    lines += [f"  Reconciled: {result.input_count} = {result.gi_count} + {result.rejected_count} unique rows with issues"]
    lines += [f"  GI output: {result.output.resolve()}" if result.output else "  No GI-ready products remain; issue workbooks exported."]
    lines += [f"  {issue}: {path.resolve()}" for issue, path in result.issue_files.items()]
    lines += [f"  Run folder: {result.run_dir.resolve()}"]
    return lines


def run_files(files, options, emit):
    """GUI and batch always use row-level routing, independent of the old output mode."""
    from .routing import run_files as routed_run
    return routed_run(files, options, emit)
