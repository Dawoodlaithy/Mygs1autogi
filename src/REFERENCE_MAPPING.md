# Current application-wide policy

The shared service now applies to General, MD General, Gsync and MD Gsync. [REFERENCE_MAPPING_PLAN.md](REFERENCE_MAPPING_PLAN.md) and README's application-wide section supersede the historical Gsync-only/preserve-upload-value policy below. Uploads use their own selected template lookup sheets and detected GPC title/code representation. GI workflows retain their distinct output assembly and code authority. All four retain distinct mandatory-field and Exception rules. Pharma remains disabled. The earlier inventory below remains reference evidence, not a restriction on the new scope.

# Reference and mapping configuration

The executable configuration is `converter/references.py`. Template paths are selected by exact configured names or an explicit `--template` override, never by fuzzy filename similarity. Product examples are not lookup authorities. RapidFuzz is already a declared dependency (`>=3.14,<4`); it is now shared by header, GPC and unit matching.

## Workflow policies

| Workflow | Output reference | Source fields | Value lookup policy |
| --- | --- | --- | --- |
| General | Upload Mygs1.xlsx, Barcodes | Header-mapped canonical MyGS1 fields | Canonical units, countries and GPC representation from its own dropdowns; six required fields |
| MD General | MD General Sheet.xlsx, Barcodes | Same canonical fields; only English brand/function, shared quantity/unit mandatory | Canonical reference values from MD dropdowns; optional Arabic stays blank; duplicates always errors |
| Gsync | Gysnc Sheet.xlsx, GI_template | Flexible source worksheet/header mapping | Canonical bilingual units/countries and code-linked GPC resolution |
| MD Gsync | MD Gysnc Sheet (1).xlsx or MD Gysnc Sheet .xlsx | Original Sheet; existing MD transformations | Same Schema GPC lookup; mode unit table or explicitly configured Gysnc unit table |

The optional MD-to-Gsync workbook is currently absent. Its existing source-format/plain-GI fallback remains available; the standalone MyGS1 and MD upload templates are never substituted. Direct/legacy runs without configured references may use a **labelled unit lookup table** in the source workbook, preserving the existing fallback. A nonblank unit without an authoritative match now goes to Mapping Review. An empty unit remains optional in GI workflows; no new row-level missing-field checks were added there.

## Inspected reference inventory

All header positions below are row 1 unless specified otherwise.

- **Upload Mygs1.xlsx**: upload template. Sheets: Barcodes, GPC DropDown Values, UnitOfMeasure DropDown Values, countries DeopDownValues. A:P is the established MyGS1 layout; metadata rows 1–4, example row 5, products row 6 onward. No product formulas. Dropdown extensions are restored as standard validations during export.
- **MD General Sheet.xlsx**: separate MD upload template. Same inspected A:P field positions but its own metadata, example, formatting, Barcode validation and lookup contents. Products begin at row 6. Shared J quantity and K unit; no separate Arabic quantity/unit and no formulas. Current GPC lookup has 5,396 rows. The configured template schema is validated before use; arbitrary reordered output templates require an explicit output mapping update.
- **Gysnc Sheet.xlsx**: GI output/field-mapping example, not an upload template. Sheets: Book1, Tax ID from Salesforce, Ready Sheet, GI_template, Issues Sheet, Original Sheet, GPC DropDown Values, UnitOfMeasure DropDown Values, countries DeopDownValues. Original/Issues use sixteen MyGS1 columns and a five-row metadata/example area. Original Sheet row 5 also supplies technical header aliases. GI_template has the established 24 headers; output records start at row 2. Ready Sheet/GI_template contain formula examples for capitalization, joins and field mapping, including external-workbook references. Formula examples are not executed or copied into GI outputs. Book1 GTINs and Tax ID from Salesforce are not used as lookup tables; company ID continues to come from the numeric filename.
- **GPC as of May 2026 v20260520 GB.xlsx**: authoritative conversion lookup. Single **Schema** sheet. BrickCode is column J and BrickTitle is K; matching code resolves headers, not these positions. Other columns describe segment, family, class, brick and attribute hierarchies. Repeated title/code pairs are deduplicated. Embedded upload GPC dropdown sheets do not replace Schema for GI conversion.
- **Products-with-Barcode-Exporter-UnderCreation.xlsx**: unassigned exporter draft/example. Sheets: Barcodes, three standard lookup sheets, Source table. Barcodes has A:T (20 fields), including Trade Name English/Arabic, Product Type, Dosage Form, Pack Info English/Arabic. Not selected as a template for any of the four configured workflows.
- **Products-with-Barcode-Pharma.xlsx**: unassigned Pharma template/example. Same sheets, with A:V (22 fields), adding Drug Registration Number and Drug Registration Date. Pharma remains disabled. The Source table in both draft workbooks starts with numeric labels 1–10, so it has no defined semantic lookup authority. Its sample values are not used to infer translations, mappings or conversions.

The shared labelled lookups are **GPC English / GPC Arabic / GPC code**, **UnitOfMeasure English / UnitOfMeasure Arabic / UnitOfMeasure Code**, and **country name Enaglish / country name Arabic** (the misspelling is present in the reference). All four implemented workflows resolve these through the shared service. See README's application-wide policy for explicit reference selection and mode-specific output representation.

## Header resolution

1. Unicode NFC, case folding, trimmed/collapsed whitespace, and harmless underscore/hyphen separators normalize headers only.
2. Exact canonical labels win over aliases and fuzzy alternatives.
3. Approved aliases are explicit in `converter/mapping.py` and `converter/config.py`: GTIN, brand_name_en/ar, functional_name/functional_name_arabic, variant_name/variant_name_arabic, unit_of_measure/uom, sku_part_number, and the other established technical aliases. Trade Name English/Arabic are approved brand aliases based on the inspected draft headers. **Description English/Arabic are not approved brand/function/variant aliases.**
4. Fuzzy header matching uses RapidFuzz full-string ratio, default **95/100**, and a **5-point** lead over the next semantically valid source column. Language and field-family constraints remain enforced even if thresholds are lowered. English never supplies Arabic; brand/function/variant, quantity/unit, and GTIN/SKU/company/ticket fields stay separate. A source column cannot feed two different fields. Shared J/K fields are used once in each language's duplicate key.
5. Missing required header mappings or competing mappings stop the file with a configuration message. They do not become row-level Empty Cells errors. Upload optional columns may be absent; their output cells remain blank. GI inputs retain their full sixteen-field schema and Original Sheet convention.

The best header row and metadata/example bands establish the source start. A plain header followed by products starts at row 2; five-row templates start at row 6. Hidden rows, filters, stale tables, gaps and selections never bound extraction. Partially populated rows are retained, including rows containing only an unmapped description. Unmapped columns are named in the activity log and audit; they are not guessed into unrelated output fields.

## Lookup safety and review

GPC retains unique exact matching first, then full-string ratio at **90/100** with a **5-point** lead over the next distinct code. Numbers and powered/non-powered distinctions must agree. No token-subset matching is used. Unresolved GPC continues to use **GPC Review**, now including explicit source worksheet, field, original value and best/runner-up scores in addition to existing title/code suggestions and reasons.

All four workflows use exact English, exact Arabic, explicit aliases and guarded fuzzy matching starting at **90/100** with a **5-point** margin, preserving canonical reference wording. Short symbols, ambiguous translations, differing scales/dimensions, count types and compound meanings are not inferred. There are no quantity conversions. Canonical English and Arabic unit text comes only from the selected reference unit table.

Unresolved nonblank GI units are rejected into `Mapping Review_<AffectedCount>_<TicketID>.xlsx`, using the workflow's existing issue layout. It includes source path, worksheet, original row, field, original value, suggestion, scores and reason. Other issues may overlap this category, but each source row appears once per category. Final duplicate detection uses the actual generated values after approved unit mapping, so `pcs` and `Piece` cannot evade duplicate checks.

No fuzzy matching is applied to GTINs, SKU/model identifiers, company/Ticket IDs, quantities, brand names, product names or variants. Upload workflows now require reliable mappings for nonblank reference values and export unresolved values to Mapping Review or GPC Review. Their existing required fields and duplicate/Exception policies remain in force.

Options: `--header-minimum-score 95 --header-minimum-lead 5 --unit-minimum-score 95 --unit-minimum-lead 5`; existing GPC options remain `--minimum-score 90 --minimum-lead 5`.

## Verification and current-source limitations

Upload and GI outputs are reopened and compared against expected mapped cell values, GTIN text and counts. Formula/error and external-link checks protect exports. Audit JSON records header decisions, original source rows, output membership and source hashes; source = ready + unique rejected is enforced. Existing duplicate normalization remains exact and independent of fuzzy matching.

The current `Input/419.xlsx` has 17 source columns and a formatted used range ending at row 3308, but only **two actual products (rows 6–7)**. Confirmed positions: Barcode B; Brand English M; Brand Arabic L; Functional English F; Functional Arabic G; Variants H/I; quantity J; unit N; target market O; GPC P; SKU K; image Q. Product Status is absent and remains blank. Description English D and Description Arabic E have no approved destination and are explicitly reported as unmapped. Both products qualify in General and MD General. The source has no Original Sheet, so legacy GI workflows require a suitable GI source; the supplied historical `tests/fixtures/35820.xlsx` is used for actual-reference GI verification instead. No missing products or lookup definitions are invented.
