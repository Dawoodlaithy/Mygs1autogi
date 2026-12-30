from collections import Counter
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
import re
import json
import hashlib

from .companies import select_company_ids
from .config import GCP_CODE, GI_COLUMNS
from .export import export
from .source import Source
from .flexible import FlexibleSource
from .gpc import Match, Suggestion
from .dropdowns import References
from .text import normalize, proper, text, trim, clean_variant, clean_general_brand_fields
from .modes import get_handler
from .issues import duplicate_groups, source_issues
from .paths import create_run_folder, require_ticket


@dataclass
class Result:
    input_count: int
    gi_count: int
    issues: dict
    review_count: int
    matches: dict
    unresolved: dict
    warnings: list
    output: Path | None
    ticket_id: str = ""
    rejected_count: int = 0
    issue_files: dict = field(default_factory=dict)
    run_dir: Path | None = None
    row_issues: dict = field(default_factory=dict)
    exception: bool = False
    source_trace: dict = field(default_factory=dict)
    category_counts: dict = field(default_factory=dict)
    audit_path: Path | None = None
    outputs: dict = field(default_factory=dict)
    candidate_counts: dict = field(default_factory=dict)
    ready_counts: dict = field(default_factory=dict)
    configuration_count: int = 0
    identical_duplicate_count: int = 0
    identical_duplicate_file: Path | None = None
    matching_audit: Path | None = None


def assemble(values, company, code, processing_date, units, warnings, mode="gsync", canonical_values=False):
    if mode in ('general', 'gsync'):
        values = clean_general_brand_fields(values)
    _, gtin, _, brand, brand_ar, function, function_ar, variant, variant_ar, quantity, unit, market, _, sku, url, _ = values
    handler = get_handler(mode)
    brand, brand_ar, function, function_ar, variant, variant_ar = handler.descriptions(
        brand, brand_ar, function, function_ar, variant, variant_ar)
    if mode in ('general', 'gsync'):
        variant = clean_variant(variant, brand, function)
        variant_ar = clean_variant(variant_ar, brand_ar, function_ar)
    quantity, unit = text(quantity), trim(unit)
    net = " ".join(filter(None, (quantity, unit))) if canonical_values else proper(" ".join(filter(None, (quantity, unit))))
    arabic_unit = units.get(normalize(unit)) if unit else None
    if unit and not arabic_unit:
        warnings.add(f"No Arabic unit lookup for {unit!r}; net_content_arabic left blank.")
    net_ar = " ".join(filter(None, (quantity, arabic_unit))) if arabic_unit else ""
    if mode == 'md' and not any(text(v) for v in (brand_ar, function_ar, variant_ar)):
        net_ar = ''
    mapped = dict(
        gtin=gtin, functional_name=function, functional_name_arabic=function_ar,
        variant_name=variant, variant_name_arabic=variant_ar,
        name=" ".join(filter(None, (brand, function, variant, net))),
        arabic_name=handler.arabic_name(brand_ar, function_ar, variant_ar, net_ar),
        net_content=net, net_content_arabic=net_ar, gcp_code=GCP_CODE, category_code=code,
        brand_name_en=brand, brand_name_ar=brand_ar, companies_to_be_added=company,
        target_market=text(market) if canonical_values else proper(market), active_from=processing_date, sku_part_number=text(sku),
        translated="0", image_remote_url=text(url),
    )
    return [mapped.get(key, "") for key in GI_COLUMNS]


def convert(path, output, matcher, processing_date: date, reference=None, units=None, data_start_row=None, mode="gsync", ticket_id=None, exception=False,
            header_minimum=95, header_lead=5, unit_minimum=None, unit_lead=5,
            sheet_name=None, company_id=None, mapping_profile=None, sheet_selector=None, mapping_selector=None,
            value_references=None, country_minimum=90, country_lead=5):
    if mode == 'pharma':
        raise ValueError('Pharma requires an explicit reference and output format. Use runner.run_files with RunOptions or --mode pharma --template --pharma-output.')
    get_handler(mode)
    unit_minimum = unit_minimum if unit_minimum is not None else 90
    require_ticket(ticket_id)
    path, output = Path(path), Path(output)
    if path.resolve() == output.resolve():
        raise ValueError("Output must not overwrite the input.")
    before = hashlib.sha256(path.read_bytes()).hexdigest()
    source = (FlexibleSource(path, data_start_row, header_minimum, header_lead, sheet_name,
                             mapping_profile, sheet_selector, mapping_selector) if mode == 'gsync'
              else Source(path, data_start_row, header_minimum, header_lead))
    try:
        if not source.products:
            return Result(0, 0, {}, 0, {}, {}, ["No product records found", *source.warnings], None, ticket_id=ticket_id, exception=exception)
        company = select_company_ids(path, company_id)
        if not company:
            raise ValueError(f"Filename stem {path.stem!r} is not a numeric company ID. Gsync requires an explicit numeric Company ID / --company-id for descriptive filenames.")
        if units is None:
            units = {}
        warnings = set()
        if reference is None and "GI_template" not in source.book:
            warnings.add("No reference GI_template formatting found; using plain fallback headers.")
        # Generate names for every actual row, including pre-existing source issues.
        mapping_reviews, unit_matches, generated = {}, {}, {}
        mapping_reviews.update(getattr(source, 'quantity_reviews', {}))
        value_audit, resolved_gpc = [], {}
        value_references = value_references or References(reference if reference is not None else source.cached,matcher,units,
            unit_minimum=unit_minimum,unit_lead=unit_lead,country_minimum=country_minimum,country_lead=country_lead)
        for p in source.products:
            values, unit_match, gpc_match, records = value_references.resolve(p.values,source.sheet.title,p.row)
            value_audit.extend(records)
            resolved_gpc[p.row] = gpc_match
            unit_matches[p.row] = unit_match
            failures = [r for r in records if r['status'] == 'review' and r['field'] != 'GPC']
            if failures:
                mapping_reviews[p.row] = {'reasons': [mapping_reviews[p.row]] if p.row in mapping_reviews else [], 'fields': failures}
            translated_units = {normalize(unit_match.english):unit_match.arabic} if unit_match.english else {}
            generated[p.row] = assemble(values,company,'',processing_date,translated_units,warnings,mode,canonical_values=True)
        sizes = {p.row: {} for p in source.products} if exception else duplicate_groups(source.products, generated)
        gi, issues, reviews, row_issues = [], {}, {}, {}
        counts, unresolved = Counter(), Counter()
        for product in source.products:
            remaining_source_issues = source_issues(product.values[0], exception)
            found = set(sizes[product.row])
            if product.row in mapping_reviews:
                found.add("Mapping Review")
            if remaining_source_issues:
                found.update(remaining_source_issues)
            else:
                # Existing source issues retain precedence over GPC lookup. New
                # duplicate issues do not conceal lookup outcomes on otherwise eligible rows.
                resolved = resolved_gpc[product.row]
                match = Match(resolved.code if resolved.status == 'accepted' else None,
                              'fuzzy' if resolved.method == 'Fuzzy' else 'exact' if resolved.status == 'accepted' else 'unresolved',
                              resolved.reason or ('Missing GPC value' if resolved.status == 'blank' else ''),
                              tuple(Suggestion(s['english'],s['code'],s['score']) for s in resolved.suggestions))
                counts[match.method] += 1
                if match.code is None:
                    found.add("GPC Review")
                    reviews[product.row] = match
                    unresolved[text(product.values[12]) or "(blank)"] += 1
                else:
                    generated[product.row][GI_COLUMNS.index("category_code")] = match.code
            if found:
                row_issues[(str(path.resolve()), product.row)] = tuple(sorted(found))
                for name in sorted(found):
                    issues.setdefault(name, []).append(product)
            else:
                gi.append(generated[product.row])
        if len(source.products) != len(gi) + len(row_issues):
            raise AssertionError("Product destination reconciliation failed.")
        run_dir = create_run_folder(output.parent, ticket_id, path.stem)
        source.value_audit = value_audit
        output, issue_files = export(run_dir / output.name, source, gi, issues, reviews, reference,
                                     ticket_id=ticket_id, generated=generated, row_issues=row_issues, sizes=sizes,
                                     mapping_reviews=mapping_reviews)
        if before != hashlib.sha256(path.read_bytes()).hexdigest():
            raise ValueError("Source changed during processing; rerun against a stable source.")
        trace = {"input_path": str(path.resolve()), "selected_sheet": source.sheet.title,
                 "header_row": source.header_row, "first_product_row": source.products[0].row,
                 "company_id": company, "worksheets": source.book.sheetnames,
                 "unmapped_headers": getattr(source, 'unmapped_headers', []),
                 "source_rows": [p.row for p in source.products], "field_mapping": source.mapping_details,
                 "record_identities": [[str(path.resolve()), source.sheet.title, p.row] for p in source.products],
                 "ready_source_rows": [p.row for p in source.products if (str(path.resolve()), p.row) not in row_issues],
                 "issue_source_rows": {k: [p.row for p in v] for k, v in issues.items()},
                 "unit_mappings": {r: vars(m) for r, m in unit_matches.items()},
                 "reference_value_mappings": value_audit,
                 "reference_columns": value_references.provenance,
                 "mapping_counts": dict(Counter(r['method'] if r['status'] == 'accepted' else 'Unresolved' for r in value_audit if r['status'] != 'blank')),
                 "source_sha256": before, "source_unchanged": True, "saved_values_verified": True}
        audit_path = run_dir / "Mapping_audit.json"
        audit_path.write_text(json.dumps(trace, ensure_ascii=False, indent=2), encoding="utf-8")
        return Result(len(source.products), len(gi), {k: len(v) for k, v in issues.items()},
                      len(issues.get("GPC Review", [])), dict(counts), dict(unresolved), sorted(warnings) + source.warnings,
                      output, ticket_id, len(row_issues), issue_files, run_dir, row_issues, exception,
                      source_trace=trace, audit_path=audit_path)
    finally:
        source.close()
