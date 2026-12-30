"""Combine multi-file Ready outputs, preserving original row identities."""
from collections import Counter
from copy import copy
from dataclasses import replace
import hashlib
import json
from pathlib import Path
import shutil
import traceback
from uuid import uuid4
from time import perf_counter

from openpyxl import load_workbook
from openpyxl.worksheet.cell_range import CellRange

from .conversion import Result
from .flexible import FlexibleSource
from .paths import create_run_folder, filename_component


def output_key(result, dest):
    if dest == 'MyGS1' and result.source_trace.get('under_registration'):
        return 'MyGS1 Under Registration'
    return dest


def merge_ready(paths, destination, output):
    from .routing import save_routed
    book = load_workbook(paths[0])
    title, start = ('GI_template', 2) if destination == 'GI' else ('Barcodes', 6)
    sheet = book[title]
    width = sheet.max_column
    headers = [c.value for c in sheet[1]]
    for row in sheet.iter_rows(min_row=start):
        for cell in row:
            cell.value = None
            cell.comment = None
            cell.hyperlink = None
    diagnostics = book['Routing Diagnostics']
    diagnostics.delete_rows(2, max(0, diagnostics.max_row - 1))
    expected = []
    for path in paths:
        source = load_workbook(path)
        try:
            original = source[title]
            if [c.value for c in original[1]] != headers:
                raise ValueError('Cannot combine incompatible destination templates.')
            for row in original.iter_rows(min_row=start):
                if not any(cell.value is not None for cell in row):
                    continue
                dest = start + len(expected)
                sheet.row_dimensions[dest] = copy(original.row_dimensions[row[0].row])
                sheet.row_dimensions[dest].index = dest
                for old in row:
                    cell = sheet.cell(dest, old.column)
                    cell.value = old.value
                    cell.data_type = old.data_type
                    cell._style = copy(old._style)
                    cell.comment = copy(old.comment)
                    cell.hyperlink = copy(old.hyperlink)
                expected.append([cell.value for cell in row])
            for row in source['Routing Diagnostics'].iter_rows(min_row=2, values_only=True):
                diagnostics.append(row)
        finally:
            source.close()
    try:
        last = start + len(expected) - 1
        for validation in sheet.data_validations.dataValidation:
            for area in list(validation.sqref.ranges):
                if area.max_row >= start and area.max_row < last:
                    validation.sqref.remove(area)
                    extended = CellRange(str(area))
                    extended.max_row = last
                    validation.add(str(extended))
        if sheet.auto_filter.ref:
            area = CellRange(sheet.auto_filter.ref)
            area.max_row = max(area.min_row, last)
            sheet.auto_filter.ref = str(area)
        save_routed(book, output, title, start, expected, width)
    finally:
        book.close()
    return len(expected)


def run_combined_files(files, options, emit):
    from .routing import (DESTINATIONS, READY_NAMES, export_identical_duplicates, family,
                          identical_duplicates, prepare_products, process_source)
    from .readers import EXTENSIONS
    product_family = family(options)
    files = list(dict.fromkeys(Path(path).resolve() for path in files))
    cache_root = Path(__file__).resolve().parents[1] / '.cache'
    staging = cache_root / ('combined-' + uuid4().hex)
    staging.mkdir(parents=True)
    input_times = {}
    configurations = {}
    prepared, completed, failed = [], [], []
    failures = 0
    try:
        # Read each source once: mappings may require a user selection.
        for index, path in enumerate(files, 1):
            options.checkpoint()
            emit(dict(kind='start_file', path=path, index=index, total=len(files)))
            source = None
            try:
                if path.suffix.lower() not in EXTENSIONS:
                    raise ValueError('Unsupported input workbook format.')
                started = perf_counter()
                digest = hashlib.sha256(path.read_bytes()).hexdigest()
                profile = (options.pharma_profiles or {}).get(str(path), options.mapping_profile)
                if profile and not isinstance(profile, dict):
                    profile = json.loads(Path(profile).read_text(encoding='utf-8'))
                source = FlexibleSource(path, options.data_start_row, options.header_minimum, options.header_lead,
                                        options.sheet_name, profile, options.sheet_selector, options.mapping_selector,
                                        routing=True, allow_empty=True)
                extras = prepare_products(source, profile, product_family, options, configurations)
                input_times[path] = perf_counter() - started
                prepared.append((path, source, profile, digest, extras))
            except Exception as error:
                if source is not None:
                    source.close()
                options.checkpoint()
                failures += 1
                failed.append(dict(path=str(path), message=str(error)))
                emit(dict(kind='file_error', path=path, message=str(error)))
        staged_options = replace(options, output_dir=staging)
        options.checkpoint()
        active = prepared
        while active:
            options.checkpoint()
            plan = identical_duplicates((path, source, extras) for path, source, _, _, extras in active)
            copies, _, conflicts = plan
            completed = []
            surviving = []
            for index, (path, source, profile, digest, extras) in enumerate(active, 1):
                try:
                    result = process_source(path, staged_options, product_family, source, profile, digest,
                                            configurations, duplicate_plan=plan, extras=extras, input_seconds=input_times[path])
                    completed.append((path, result))
                    surviving.append((path, source, profile, digest, extras))
                except Exception as error:
                    options.checkpoint()
                    failures += 1
                    failed.append(dict(path=str(path), message=str(error)))
                    emit(dict(kind='log', message=traceback.format_exc()))
                    emit(dict(kind='file_error', path=path, message=str(error)))
                finally:
                    emit(dict(kind='progress', completed=index, total=len(active)))
            if len(surviving) == len(active):
                break
            # Recompute retained rows and conflicts after a source fails.
            active = surviving
        if not completed:
            return failures
        for path, result in completed:
            if result.configuration_count:
                failures += 1
                for destination, message in result.source_trace.get('configuration_errors', {}).items():
                    emit(dict(kind='log', message=f'{path.name}: {destination} configuration review: {message}'))
        options.checkpoint(final=True)
        run = create_run_folder(options.output_dir, options.ticket_id, 'Combined')
        duplicate_file = export_identical_duplicates(
            run, options.ticket_id, product_family,
            [(path, source.sheet.title, copies.get(path, {})) for path, source, _, _, _ in active])
        duplicate_count = sum(result.identical_duplicate_count for _, result in completed)
        outputs, issue_files, counts = {}, {}, Counter()
        ready_counts = {dest: 0 for dest in DESTINATIONS}
        source_traces = []
        for dest in DESTINATIONS:
            groups = {}
            for _, result in completed:
                if dest in result.outputs:
                    key = output_key(result, dest)
                    groups.setdefault(key, []).append(result)
            for key, group in groups.items():
                count = sum(r.ready_counts[dest] for r in group)
                prefix = 'UnderRegistration_' if key != dest else ''
                output = run / f'{prefix}{READY_NAMES[dest]}_{count}_{filename_component(options.ticket_id)}.xlsx'
                if merge_ready([r.outputs[dest] for r in group], dest, output) != count:
                    raise ValueError('Combined Ready counts do not reconcile.')
                outputs[key] = output
                ready_counts[dest] += count
        for index, (path, result) in enumerate(completed, 1):
            counts.update(result.category_counts)
            copied_issues = {}
            for label, original in result.issue_files.items():
                target = run / (f'{index}_' + filename_component(path.stem, maximum=30) + '_' + original.name)
                shutil.copy2(original, target)
                issue_files[f'{index}:{label}'] = target
                copied_issues[label] = str(target)
            trace = dict(result.source_trace)
            trace['outputs'] = {dest: str(outputs[output_key(result, dest)]) for dest in result.outputs}
            trace['issue_files'] = copied_issues
            if result.identical_duplicate_count:
                trace['identical_duplicate_file'] = str(duplicate_file)
            source_traces.append(trace)
        trace = dict(workflow=product_family, combined=True, sources=source_traces, failed_sources=failed,
                     input_paths=[str(p) for p in files], cross_file_duplicate_gtins=sorted(conflicts),
                     identical_duplicate_count=duplicate_count,
                     identical_duplicate_file=str(duplicate_file) if duplicate_file else None,
                     ready_counts=ready_counts, outputs={k: str(v) for k, v in outputs.items()})
        from .pharma_review import save_audit
        decisions = [d for source_trace in source_traces for d in source_trace.get('matching_decisions', [])]
        matching_audit = save_audit(run, filename_component(options.ticket_id), decisions)
        audit = run / 'combined_audit.json'
        audit.write_text(json.dumps(trace, ensure_ascii=False, indent=2, default=str), encoding='utf-8')
        input_count = sum(r.input_count for _, r in completed)
        rejected = sum(r.rejected_count for _, r in completed)
        if input_count != rejected + duplicate_count + sum(ready_counts.values()):
            raise ValueError('Combined products do not reconcile.')
        result = Result(input_count, sum(ready_counts.values()), dict(counts), counts.get('GPC Review', 0),
                        {}, {}, [w for _, r in completed for w in r.warnings], next(iter(outputs.values()), None),
                        ticket_id=options.ticket_id, rejected_count=rejected, issue_files=issue_files,
                        run_dir=run, exception=completed[0][1].exception, source_trace=trace,
                        category_counts=dict(counts), audit_path=audit, outputs=outputs,
                        candidate_counts={dest: sum(r.candidate_counts.get(dest, 0) for _, r in completed) for dest in DESTINATIONS},
                        ready_counts=ready_counts, identical_duplicate_count=duplicate_count,
                        identical_duplicate_file=duplicate_file, matching_audit=matching_audit, configuration_count=sum(r.configuration_count for _, r in completed))
        for destination, output in outputs.items():
            emit(dict(kind='log', message=f'{destination} combined Ready: {output}'))
        if matching_audit:
            emit(dict(kind='log', message=f'Matching audit: {matching_audit}'))
        if duplicate_file:
            emit(dict(kind='log', message=f'Identical duplicates: {duplicate_file}'))
        emit(dict(kind='result', path=Path(f'Combined ({len(completed)} files)'), result=result, mode='routed'))
        emit(dict(kind='log', message=f'Combined: {input_count} products, {result.gi_count} ready, {rejected} rejected, {duplicate_count} identical copies. Folder: {run}'))
        return failures
    finally:
        for _, source, _, _, _ in prepared:
            source.close()
        # Only this invocation's exclusively created cache directory is removed.
        if staging.resolve().parent == cache_root.resolve() and staging.name.startswith('combined-'):
            shutil.rmtree(staging)
