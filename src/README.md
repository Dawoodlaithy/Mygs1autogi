Use **Restart** at the top right to relaunch the app and load saved script updates. Restart is disabled during processing. Exported workbooks remain saved; unsaved selections reset.

The desktop defaults to **Independent**. Each new attachment starts checked and Pending. **Run Conversion** processes checked pending or cancelled workbooks in order, with separate outputs. Completed workbooks and those with product issues (**Review required**) stay out of later runs.

Choose **Combined** before running related workbooks together to check duplicates across those files and merge compatible Ready sheets. Command-line batch runs keep this combined behavior. To include a completed workbook again, highlight it and the other desired rows and choose **Reprocess selected**. Highlighting a row is separate from checking its Run box.

If a workbook fails, correct it at its existing path and click **Retry failed**. **Clear completed** removes finished attachments while keeping failed and pending files in the list.

Pharma **Pack Info Arabic** spells English letters using Arabic letter names in their original order, e.g. `PVDC` becomes `بي في دي سي`. This applies only to that column; English pack information and other Arabic fields retain their existing rules. Numeric dimensions still use `*` for multiplication.

Target Market uses canonical country names separated by commas without spaces in all modes. Dubai and Dubar map to United Arab Emirates. Input lists accept commas, semicolons and the word `and`; repeated countries are removed in first-seen order. Unrecognized countries remain in Mapping Review.

For General, Gsync and General Import only, repeated brand and functional-name phrases are removed from the Variant fields before conversion and GI name generation. This cleanup is disabled for every MD and Pharma workflow. Matching uses whole phrases, ignores English case, and recognizes Arabic spelling equivalents such as final ya/alif maqsura and ta marbuta/ha. Brand and functional-name fields remain unchanged; original input files are preserved.

Unicode fractions in product data are converted to plain fractions during conversion and MyGS1 issue extraction: `½ = 1/2`, `¾ = 3/4`, `¼ = 1/4`, `⅜ = 3/8`. Mixed numbers remain readable (`2½ = 2 1/2`). Original input files remain unchanged.

Rows whose cleaned Barcode/GTIN is exactly `6221234567891` are ignored as template examples in every conversion mode. They are excluded from product counts, validation, Ready files and issue files; source row numbers of other products are preserved.

Pharma **Drug Registration Date** exports use Excel date format `dd/mm/yyyy` (for example, `05/11/2026`). Recognizable day-first dates normalize separators and zero padding (for example `21-8-2025` becomes `21/08/2025`); ISO dates and English month names are also accepted. Dates are stored as real Excel dates. Impossible dates and unreadable values such as `unknown` produce Invalid Data feedback, while dates after today are rejected. Blank dates retain the existing mandatory-field checks.

In Pharma mode, **Run conversion** stays clickable while idle. Clicking it validates attachments and Ticket ID and displays any blocking reason in a dialog and the activity log. Run is disabled during active processing.

## Optional MyGS1 feedback review

After submitting to MyGS1, choose **Issue GTK > 1. MyGS1 Issue Review**. Paste the complete tab-separated error table, including **Row number**, **Error Count**, **Column Name** and **Error Type**. For database trade-name conflicts in any mode, use **Attach Brand Names** to select the customer's export. Its **Trade Name** worksheet needs **Trade Name English** and **Trade Name Arabic** columns. Click **Validate**, then **Select Ready workbook** and choose the exact workbook submitted. Select an output folder. No conversion or Ticket ID is required.

Compare flagged names with registered pairs and search by name, ID or sector. **Approve row** applies the selected pair to one row. **Approve same pair** covers flagged rows with the same submitted names and error direction. **Confirm and export** combines fully corrected and unaffected rows in one Clean or Upload workbook in submitted order. Rows with outstanding errors stay in Errors. Grouped barcode conflicts display ?Barcode already exists? on each affected row. The attachment is optional and applies only to this review.

Matching uses the original Excel row numbers before products are compacted. For a Product SKU error with no row number, the SKU in `Product SKU already exists in database ...` is matched exactly against the Ready SKU column, only when one product matches. Missing, unknown or duplicate SKUs require correction; Missing-row Product Barcode errors use every GTIN listed in the message, each requiring one exact match in the Ready sheet. Leading zeros are preserved. Grouped browser rows may omit both Row number and Error Count; the preview labels these as Lookup by GTIN. Counts are never interpreted as row numbers. Unknown or duplicate GTIN matches stop export for correction. Missing, malformed, header, empty or out-of-range rows must be corrected before export; no files are created for unmatched pasted errors.

MyGS1 Issue Review exports each unresolved category separately, for example `Barcode Already Exists_5.xlsx` and `Registration Conflict_1.xlsx`. A product appears once per applicable workbook and counts once in the overall total. Yellow cells mark affected fields. The Errors cell shows a short description and its Excel comment contains the original message. Clean and fully corrected products stay together in submitted order. Existing files are preserved.

Input product tables may have headers and first products at arbitrary Excel rows, including Pharma. Header detection has no 30-row cap; blank rows and recognized instructions, mandatory indicators and example rows are skipped without assuming a fixed five-row template preamble. A product immediately following mandatory instructions is retained. Intermediate gaps and hidden product rows do not stop reading, and original Excel row numbers remain in diagnostics. Output template row positions remain fixed.

## Flexible input and completion update (November 2026)

Desktop and batch processing accept `.xlsx`, `.xlsm`, `.xls`, `.xlsb`, and `.csv` inputs through the shared routing pipeline. CSV imports accept comma, semicolon and tab delimiters with UTF-8, UTF-16 with BOM, or Windows-1256 encoding. Supply full barcodes as text. Scientific notation in CSV barcodes triggers Routing Review. Openpyxl reads XML workbooks, xlrd reads legacy XLS including cell number formats, and python-calamine reads binary XLSB. Text identifiers retain leading zeros; no reader can recover digits already lost when Excel stored an identifier as a number. Inputs are read without executing macros and outputs remain `.xlsx`.

Product tables can have arbitrary worksheet names and delayed headers. English and supported Arabic aliases, punctuation normalization, and conservative fuzzy mapping are shared across product families. Ambiguous sheets and mappings require selection. Metadata and example rows are skipped; product rows with blank GTIN still route to Import. Required fields and reference checks continue to apply.

Unambiguous reversed brand languages are swapped or moved to an empty destination before validation. Mixed or conflicting brands receive `Brand Language Review`. Arabic multiplication signs become `*`. English letters in Arabic fields, including Pharma pack information and generated GI fields, produce `English Character in Arabic Data` and block ready output even with Exception enabled. Original cells remain in routing audit information. MD rows with no Arabic brand, functional name or variant produce no Arabic net content or generated Arabic name.

Issue reports use a first-column `Issue` field with short labels separated by `; `. They preserve original source columns and include a Routing Diagnostics worksheet. Ready files keep their required upload column order.

Results are saved automatically under `Output/<ticket>/<run folder>/`. **Open Output Folder** opens the output directory. Clearing attachments leaves saved files in place.

This section supersedes older format and issue-layout descriptions below.

# MyGS1 validator and GI desktop/batch converter

## Attach Excel or CSV files with drag and drop

The desktop attachment area accepts native Windows file drops through `tkinterdnd2`. Drop one or several files onto the list or the surrounding **Drag Excel or CSV files here or click Browse / Attach Files.** area. Files are attached in order; conversion starts only when you click **Run conversion**. Browse, Remove Selected, Clear, modes, Ticket ID, mappings, and mixed-GTIN routing keep their existing behavior.

Both Browse and dropping use the same validation. Only `.xlsx` is supported by the application; `.xls`, `.xlsm`, folders, missing/unreadable files, Excel `~$` temporary files, and duplicate full paths are skipped with reasons in the copyable activity log. Windows case variations of a path count as duplicates; distinct files with the same basename are allowed. Tcl list parsing preserves spaces, Arabic, parentheses, and accessible UNC/network paths. A mixed selection still adds its valid files and reports attached/skipped counts.

While a conversion runs, drops are rejected with **Conversion is running. Add files after the current run finishes.** The captured run list stays unchanged. Drops work again after success or failure. If native TkDnD initialization fails, the application keeps its single Tk window and Browse remains usable; the attachment hint shows that drag and drop is unavailable and the activity log records the underlying error.

Dependencies and bundled native TkDnD resources are managed by `uv` (`tkinterdnd2>=0.7,<1`, locked in `uv.lock`). From the project root, run `uv sync --project src` and then `uv run --project src python src/main.py`. From `src`, use `uv run main.py`, or launch the existing `Run_Converter.bat`. Python must include Tkinter. Batch commands do not import or initialize Tkinter/TkDnD or require a graphical display. This project has no executable/freezer configuration to update; its Windows launcher uses the installed wheel's native resources.

Automated coverage includes filesystem validation, actual Tcl list parsing, native target registration, single-root startup and Browse fallback, drops during successful/failed conversions, and dropped workbooks reaching the routing pipeline. Native library loading and the Windows launcher are smoke-tested with hidden windows. Physical Explorer-to-window dragging and access to a live network share still require a manual desktop check: drop mixed `.xlsx`/unsupported files, verify counts and unchanged settings, then run conversion and check that another drop is refused until completion.

## Automatic routing of mixed worksheets

GUI and batch runs now route **each product independently**. The selected mode controls the product family and its validation policy, rather than choosing one output format for the whole workbook. This behavior supersedes the older single-destination workflow descriptions below; the lower-level adapters remain available for schema-specific validation/export tests.

| Cleaned Barcode/GTIN | Intended destination | Ready filename |
|---|---|---|
| Starts literally with `622` | Family-specific MyGS1 upload | `MyGS1_Ready_<Count>_<TicketID>.xlsx` |
| Any other nonblank value | Exact 24-column `GI_template` | `GI_Ready_<Count>_<TicketID>.xlsx` |
| Blank, with other product data | Family-specific barcode-free Import | `MyGS1_Import_Ready_<Count>_<TicketID>.xlsx` |

GTIN cleanup trims surrounding whitespace and numeric `.0` artifacts. It preserves leading zeros and digit length: `0622...` routes to GI, and numeric zero remains `0`. Literal `N/A` and `None` text are nonblank. Unreadable numeric identifiers, Excel errors, and unavailable GTIN formula caches are held as **Routing Review**, never turned into Import products. GTIN prefixes are application routing criteria and do not establish country of origin.

The converter keeps up to eight reference configurations in memory across runs in the same application session. Changes to template or lookup paths, file size, modification time, file identity or matching thresholds trigger a reload. Restarting clears this cache. The GI exporter reuses a one-row copy of the reference header. Each source audit records `reference_cache_hits` by destination and `timings` in seconds for input, routing, references, validation, export and reconciliation. Export includes save verification. Combined runs report these measurements inside each source entry, excluding shared batch work and final merging.

Customer exports with Brand English, Functional Name English and Net Content are recognized as product tables even when they include bilingual GPC columns. Repeated header rows are skipped. The converter reads Brand English and Brand Arabic separately. For Unit Of Measures, Target Market and GPC, it uses the English value first and falls back to the matching Arabic column when the English cell is blank. Description English, Description Arabic and sharing metadata stay in the original data. Blank barcodes route to Import. When two exports cover the same products without GTINs, choose one export to avoid importing both copies.

All seven selections use this service: General, Gsync, MD General, MD Gsync, Import General, Import MD, and Pharma. General/Gsync/Import General use General product rules; both MD modes and Import MD use MD rules. Import mode preserves and routes populated barcodes. Sheets may have arbitrary names and column order. A missing GTIN column permits Import candidates; ambiguous possible GTIN columns require confirmation. Hidden/filtered rows and products after intermediate blanks are included, while metadata, examples, blank rows, and unused formula-only rows are excluded.

General destinations use `Upload Mygs1.xlsx` and `Import General.xlsx`; MD destinations use `MD General Sheet.xlsx` and `Import MD.xlsx`. GI uses its configured reference, including the declared MD GI lookup-only fallback. All destinations use the shared conservative UOM/GPC/country resolver. Upload and Import values follow their configured dropdown representation; GI category codes are BrickCodes. Missing destination configuration blocks only its affected rows; compatible destinations still complete. An unrelated upload template is never substituted.

Pharma uses an explicitly selected Pharma reference (`--template` or `--upload-template`, or `Reference/Pharma Upload Template.xlsx`). Its barcode-free route additionally needs a compatible **Pharma Import** template (`--import-template` or `Reference/Pharma Import Template.xlsx`) with the inspected Pharma fields minus Barcode, mandatory instructions at row 4, examples at row 5, and correctly configured lookups/dropdowns. No authoritative Pharma Import workbook is bundled. Without it, blank-GTIN Pharma rows are exported for configuration review while configured Pharma MyGS1/GI destinations continue. `--pharma-output` is retained only for command compatibility and cannot override GTIN routing.

Company ID is required **only for GI rows**. Use **Set selected file Company ID** first, then the default Company ID, then an entirely numeric filename stem. Company fields accept one or more numeric IDs separated by commas, for example `32276,19082912`; spaces around IDs are removed. Explicit IDs override numeric filenames. Batch also accepts `--company-ids ids.json`, an object mapping absolute source paths to Company IDs. Ticket ID and digits embedded in descriptive filenames are never substitutes. Unresolved GI company IDs do not stop valid MyGS1/Import output.

Duplicate checks span the whole source before ready products are separated: nonblank GTINs, and independent normalized English/Arabic Brand + Functional Name + optional Variant + Net Content + canonical UOM keys. All occurrences are flagged; incomplete language keys and blank GTINs do not form groups. Exception allows duplicates where supported but never suppresses required fields or reference/configuration errors. MD General and Import MD retain their policy prohibiting Exception. Generated `Issues` feedback is recomputed; explicitly supplied source business issues retain their established handling.

Every populated issue is exported as `<Issue Name>_<Destination>_<Count>_<TicketID>.xlsx`. MyGS1/Import issues use their compatible destination template; GI issues preserve the source layout. If a destination template itself is unavailable, configuration-review exports preserve source evidence without substituting another schema. A separate **Routing Diagnostics** sheet records source file, worksheet, original row, intended destination, cleaned GTIN, and reasons. Required template columns remain intact. A rejected row may appear in several issue files, once per file, and never in a ready file.

GUI results and batch logs show candidates/ready counts for each destination, unique rejected/configuration-blocked rows, issues, and generated paths. Per-ticket/per-source folders contain `routing_audit.json`. Saved workbooks are reopened to check counts and values, and the source SHA-256 must remain unchanged. Reconciliation is:

```text
source products = MyGS1 ready + GI ready + Import ready + unique rejected/configuration-blocked
```

Example:

```powershell
python main.py "../Input/mixed products.xlsx" --mode general --ticket-id 113847 --company-id 33997
python main.py --batch --mode md --general --ticket-id 113847 --company-ids ids.json
python main.py --batch --mode pharma --ticket-id 113878 --upload-template "Reference/Pharma Upload Template.xlsx" --import-template "Reference/Pharma Import Template.xlsx" --company-id 33997
```

Use `--upload-template`, `--import-template`, and `--gi-template` for destination-specific overrides. Legacy `--template` still applies to the previously selected workflow's reference role. `--sheet`, `--mapping-profile`, and `--data-start-row` apply to flexible source reading across families. Batch exits 1 for file failures or configuration-blocked rows, while retaining all successful destinations; ordinary validation issue-only results remain successful processing runs.

## Import without Barcode/GTIN

Attach Excel, enter Ticket ID, select **Import**, select **General** or **MD**, then Run. The separate Import selector is required. The application loads **Reference/Import General.xlsx** or **Reference/Import MD.xlsx** explicitly; missing references stop the workflow. Existing General, MD General, Gsync and MD Gsync retain their rules. Pharma configuration is described below.

Both inspected Import templates use **Barcodes**, headers on row **1**, metadata on rows **2–4**, examples on row **5**, and products from row **6**. Their actual layout is:

| Columns | Fields |
| --- | --- |
| A–B | Enter Data Below:, Type |
| C–D | Brand Name English, Brand Name Arabic |
| E–F | Functional Name English, Functional Name Arabic |
| G–H | Variant English, Variant Arabic |
| I–J | Net Content, Unit Of Measures (shared by both languages) |
| K–N | Target Market, GPC, Sku Number, Image URL |

There is no Barcode/GTIN or Product Status column. Import never validates or generates GTINs, exports a Duplicate GTINs file, requires a numeric filename, or adds GI columns. Supplied source barcodes are retained only in `Import_audit.json`. Source file, worksheet and original row number identify each record.

Import General requires English and Arabic brand/function, net content and unit. Import MD requires English brand/function, net content and unit; Arabic descriptions are optional and stay blank when absent. Both variants are optional, whitespace is missing for required fields, and zero is valid. Complete English and Arabic description combinations are compared independently using canonical units; every duplicate occurrence is flagged. **Exception** permits description duplicates in Import General but never missing fields or unresolved references. Import MD disables Exception and rejects it in both CLI and processing API.

Both workflows reuse shared header/reference mapping and validation. Their own `UnitOfMeasure DropDown Values`, `GPC DropDown Values`, and `countries DeopDownValues` sheets provide canonical English unit, country and GPC labels. Both current templates explicitly expect **GPC titles in L**. Approved bilingual aliases and guarded fuzzy matching retain existing thresholds and safeguards; uncertain values require review. Descriptions, punctuation, SKU/model values and quantities are preserved. Optional reference blanks remain blank.

Flexible source detection accepts reordered headers and different sheet names, includes hidden/filtered rows, continues past gaps, and retains partial products. Ambiguous sheets require selection with detected counts. Issue messages are recomputed when corrected exports are reprocessed.

Ready filenames are `Import_General_Ready_<Count>_<TicketID>.xlsx` and `Import_MD_Ready_<Count>_<TicketID>.xlsx`. Populated issue files use `Duplicate Data`, `Empty Cells`, `Mapping Review` (unit/country), or `GPC Review`, followed by affected count and Ticket ID. No empty ready workbook is generated; issue-only runs report **Ready to import: 0**. All use the selected Import template, preserving rows 1–5, widths, formatting, dropdowns and lookup tabs. Issues append **O: Issues** to these fourteen-column templates, with original values, suggestions, scores, reasons and source-row traceability. Run folders preserve overwrite protection.

Saved workbooks are reopened to verify product values, row counts and source-row coverage. Each row appears once per applicable issue file, and **source = ready + unique rejected**; overlapping issue counts are not summed. The audit records reference decisions, original source values, output memberships and source hashes.

From the project root:

```powershell
uv run --project src python src/main.py --batch --mode import --import-type general --ticket-id 35820
uv run --project src python src/main.py --batch --mode import --import-type general --exception --ticket-id 35820
uv run --project src python src/main.py --batch --mode import --import-type md --ticket-id 35820
```

Batch/positional-file Import commands require `--import-type`; `md --exception` is rejected. GUI selection and Exception preferences are isolated across consecutive workflows. See [Import verification and template inventory](tests/artifacts/import/REPORT.md). Full regression: **170 passed, 2 skipped**. Products used for Import verification are synthetic; the current Input folder is empty, so no production Import result is claimed.

Local Python conversion using Tkinter/ttk, openpyxl, and RapidFuzz. MD and Gsync share units, GPC title lookup, duplicate detection and GI assembly; Gsync additionally supports flexible source layouts and source-layout issue exports. Input workbooks and previous results remain unchanged. No GTK, Automation V2, APIs, or external services are used.


## Shared reference mapping: all implemented workflows

The application-wide scope supersedes the earlier Gsync-only mapping release. General, MD General, Gsync, MD Gsync, Import General and Import MD all use `converter/dropdowns.py` before validation and duplicate detection. See [the amended implementation plan](REFERENCE_MAPPING_PLAN.md).

[Verification report](tests/artifacts/shared-reference-mapping/REPORT.md): full suite 161 passed, 2 skipped; final focused checks 40 passed. The current 28-row production source reconciles to 24 ready + 4 uniquely rejected in General, MD General and Gsync. MD Gsync's compatible 523-row fixture reconciles to 0 ready + 523 uniquely rejected under its existing source/duplicate rules.

| Workflow | Canonical lookup authority | Ready output |
| --- | --- | --- |
| General | Selected Upload Mygs1.xlsx lookup sheets | Upload Mygs1 Barcodes, A:P |
| MD General | Selected MD upload template lookup sheets | MD upload Barcodes, A:P |
| Gsync | Selected Gsync GI reference | 24-column GI_template |
| MD Gsync | Selected MD GI reference; explicitly configured Gysnc Sheet.xlsx lookup-only fallback when absent | 24-column GI_template, MD casing/name rules |
| Import General | Selected Import General.xlsx lookup sheets | Import Barcodes, A:N; no Barcode |
| Import MD | Selected Import MD.xlsx lookup sheets | Import Barcodes, A:N; no Barcode |

The MD fallback is a declared shared GI lookup source, logged and recorded in the audit; it does not replace the MD output template. Upload workflows never borrow the other workflow's lookup tables. GI Arabic GPC supplementation remains explicitly code-linked and cannot replace canonical titles/codes. Unknown or incompatible references cause review/configuration errors. Pharma uses its explicitly selected reference with the shared mapping service.

All modes use exact English, linked exact Arabic, approved aliases (including Pc/Pcs/Pece), then guarded nearest matching at 90/100 with a five-point distinct-entry margin. Unit/country/GPC thresholds remain configurable through the existing CLI switches. GTINs, quantities, identifiers and duplicate keys are never fuzzily matched, and descriptions are never translated. No quantity conversion occurs.

Uploads write canonical English units/countries and accepted English GPC titles. A template whose GPC validation explicitly points to the code column instead receives a validated code; ambiguous validation ranges fail configuration. Both current upload templates expect titles. Formatting, rows 1?5 and lookup sheets stay intact, products start at row 6, and no GI columns are introduced. GI outputs use the canonical unit once in net content, its paired Arabic label where present, canonical countries and authoritative BrickCodes; MD/Gsync description casing and Arabic-name assembly remain separate.

General still requires its six established fields. MD General still requires English brand/function, net content and unit, allows blank Arabic, and rejects Exception. GI workflows gain no upload mandatory-field checks. Blank optional upload GPC/country fields stay blank; GI missing-GPC/source-issue precedence remains unchanged. Exception never bypasses unresolved mappings in any workflow.

Original records are retained for issue exports and audits. Ready rows and duplicate comparisons use canonical values. Unit/country failures produce Mapping Review; GPC failures produce GPC Review only, never a second equivalent mapping category. Upload review workbooks use the selected upload template with Q Issues and R:T worksheet/row/reference diagnostics. Other existing issue categories and filenames remain. GI review workbooks keep their established layouts and append reference diagnostics. A row appears once per applicable category and never in ready output with active issues. All saved files are reopened and verified; source = ready + unique rejected.

General_audit.json (uploads) and Mapping_audit.json (GI) record reference provenance, original and accepted values, code, method, score, margin, reasons, suggestions and source-row destinations. Console/GUI logs report mapping-method counts. Services and caches are created per run, preventing reference/settings leakage across workflows. Existing openpyxl and RapidFuzz dependencies suffice.

## Exact-then-fuzzy reference mapping

Source columns now resolve by exact normalized header, approved alias, then conservative RapidFuzz matching (**95 score / 5-point margin**). Reordered input columns are exported into the selected template's intended fields. Language and field-family constraints prevent English/Arabic, brand/function/variant, quantity/unit and GTIN/SKU confusion. Missing required mappings stop the file with a configuration error. See [the reference inventory, workflow policies and confirmed field mappings](REFERENCE_MAPPING.md).

GI workflows keep GPC matching at **90 / 5**, with number and powered/non-powered distinctions. Gsync resolves units, GPC and countries through the bilingual dropdown workflow below, with **90 / 5** starting thresholds. All four workflows now use the shared **90 / 5** starting thresholds. Unresolved nonblank units/countries produce a separate **Mapping Review** workbook; unresolved GPC retains **GPC Review**. Duplicate checks run against final exported names after approved unit mapping. Upload modes normalize only the three reference fields; their other source values and output formats remain unchanged.

Optional batch settings: `--header-minimum-score`, `--header-minimum-lead`, `--unit-minimum-score`, `--unit-minimum-lead`. RapidFuzz was already installed and declared; no new third-party dependency is needed. Saved files are reopened and checked for mapped values, counts, GTIN text, errors and external links. Per-run audit JSON records header decisions and source-row membership.

The [earlier verification report](tests/artifacts/reference-mapping/20260927_223041/REPORT.md) records two accepted products from the reordered `Input/419.xlsx` in each upload workflow, and reconciled historical GI sample runs. It also lists unresolved optional Description-column mappings and the missing optional MD-to-Gsync reference.

## MD workflows

Select the main **MD** option. Its separate **General** checkbox chooses the output workflow and defaults to unchecked:

- **Unchecked: MD Gsync — Convert to the existing GI output format.** This retains the existing MD converter, 24-column GI_template, capitalization and Arabic-name rules, GPC/unit lookups, numeric company filename, processing date, GCP and issue exports. It does not gain upload missing-field checks.
- **Checked: MD General — Validate and export using the MD upload template.** This uses `src/Reference/MD General Sheet.xlsx`, accepts descriptive filenames and preserves source text, models, variants, punctuation, quantity values and cleaned GTIN text. It does not generate GI fields; reference mapping now applies before upload validation.

The MD General checkbox is hidden outside MD and has no effect on standalone General, Gsync or Pharma. **Exception is disabled and unchecked in MD General**: duplicates are always errors. Its helper reads “MD General allows blank Arabic fields. Duplicate product data and GTINs are not allowed.” Other workflows retain their existing Exception behavior; leaving MD General restores the previous Exception preference. The run captures the effective settings, Ticket ID, mode, files and template; switching workflows does not carry the upload template into MD Gsync. Activity and completion messages name the active workflow.

```powershell
uv run --project src python src/main.py --batch --mode md --ticket-id 35820
uv run --project src python src/main.py --batch --mode md --general --ticket-id 35820
uv run --project src python src/main.py --batch --mode md --exception --ticket-id 35820
```

`--general` with any mode other than `md` is rejected. **`--mode md --general --exception` is rejected** with an explanation that MD General must always reject duplicate product data and GTINs. The processing API enforces the same restriction. `--template` is an explicit override; the GUI offers Browse recovery if the configured MD upload template is missing. Unconfigured lookalike filenames are ignored rather than selected fuzzily. There is no automatic substitution of a GI or standalone MyGS1 reference. The existing MD-to-Gsync references remain `MD Gysnc Sheet (1).xlsx` / `MD Gysnc Sheet .xlsx`; these are distinct from the new upload workbook.

### Inspected MD upload template and mapping

The supplied **MD General Sheet.xlsx** has **Barcodes**, headers on row **1**, descriptions/remarks/mandatory metadata on rows **2–4**, the example on row **5**, and product data starting at row **6**. Its inspected order is:

| Columns | Fields |
| --- | --- |
| A–C | Enter Data Below:, Barcode, Type |
| D–E | Brand Name English, Brand Name Arabic |
| F–G | Functional Name English, Functional Name Arabic |
| H–I | Variant English, Variant Arabic |
| J–K | Net Content, Unit Of Measures (shared by both languages) |
| L–P | Target Market, GPC, Sku Number, Image URL, Product Status |

There are no separate Arabic quantity/unit columns and no formulas. Supporting sheets are **GPC DropDown Values** (5,321 rows), **UnitOfMeasure DropDown Values** (211 rows), and **countries DeopDownValues** (249 rows). Column widths and metadata styles are preserved. The Barcode text-length validation covers B6:B49 (12–13 characters); lookup dropdowns cover K, L and M from row 6. Excel x14 dropdowns are restored as standard Excel validations using their original formulas/ranges. Validation ranges extend to cover exported products when necessary. Template metadata and validations are preserved, but the application applies the four required fields below; Arabic fields and both variants are optional regardless of historical metadata flags.

The MD field mapping is explicitly checked before product validation. Unmapped, reordered, additional or changed schema fields cause a configuration error requiring an updated mapping; they never silently become missing values for every product. This release supports the inspected A:P MD layout, not arbitrary future MD schemas.

MD General requires **D (Brand Name English), F (Functional Name English), J (Net Content), and K (Unit Of Measures)** independently. Zero is valid and whitespace is blank. **Brand Name Arabic, Functional Name Arabic, Variant Arabic, and English Variant are optional**. Blank/whitespace Arabic values are preserved without translation or English substitutions, and partial Arabic descriptions are allowed.

Duplicate checks always apply. English tuples are checked whenever English brand, function, quantity and unit are populated, even if Arabic is empty. Arabic tuples are checked only when Arabic brand, Arabic function, quantity and unit are populated; a blank optional variant is allowed. Incomplete Arabic descriptions do not create keys or false duplicate groups. Existing whitespace/NFC/case/numeric normalization applies only to comparison. All occurrences of duplicate descriptions and cleaned nonblank GTINs are rejected, including the first. GTIN leading zeros and original lengths are preserved. Its separate files are:

- `MD_General_Ready_<ReadyCount>_<TicketID>.xlsx`
- `Duplicate Data_<AffectedCount>_<TicketID>.xlsx`
- `Empty Cells_<AffectedCount>_<TicketID>.xlsx`
- `Duplicate GTINs_<AffectedCount>_<TicketID>.xlsx`

Each uses the MD template, its lookup sheets and Barcodes product area. Issue details use Q: Issues, appended after the template's sixteen columns, or the existing Q Issues column on a compatible reference. Only populated files are emitted. Each affected record appears once per applicable category; ready records have no active issues. Reprocessing recomputes Q messages, removing stale missing-Arabic errors from earlier exports. Zero ready products is reported explicitly. Standalone General retains its six mandatory fields and existing Exception behavior; MD Gsync remains unchanged.

The shared upload engine reads all source records, includes hidden/filtered rows, continues past blank rows, prefers Barcodes and prompts with sheet counts only when ambiguous. Outputs are reopened and checked against source values and row identities. The per-run `General_audit.json` records **MD General** as its workflow and reconciles source = ready + unique rejected; source hashes must remain unchanged.

Earlier verified production source `Input/18797.xlsx` was verified under the updated rules: **26 read = 26 ready + 0 rejected**, with no duplicate or missing-field issues. Its blank Arabic values were preserved, the saved output was reopened and checked, and the source SHA-256 remained unchanged. This source has no Original Sheet; the unchanged legacy MD Gsync parser requires Original Sheet. Existing MD Gsync regression tests use suitable Original Sheet fixtures. The optional MD-to-Gsync mapping reference remains unavailable, so its reference-dependent tests are skipped.

## General mode

Normal workflow: **Attach Excel → Enter Ticket ID → Select General → optionally enable Exception → Run**. General automatically loads `src/Reference/Upload Mygs1.xlsx` and detects the source sheet by MyGS1 headers, preferring **Barcodes**. A sole compatible sheet (including Feedback) is used automatically. Only ambiguous workbooks prompt for a sheet, using a dropdown with the compatible sheet names. Each attachment is resolved separately; worksheet names never need to be typed in the GUI.

There is no routine template selector. If the template is missing, General displays **“Upload Mygs1.xlsx was not found in src\Reference. Please select the template.”** and offers **Browse** for recovery. It never substitutes a GI template. The supplied Upload workbook has now been tested, including its three Excel x14 dropdowns. These are restored as standard Excel data validations on export, preserving their lookup formulas and cell ranges.

General exports MyGS1 workbooks with product data in **Barcodes**, original A:P columns, template rows 1–5, and supporting lookup sheets. Formatting, column widths, dropdowns and lookup references survive export. Source description values and capitalization are preserved. Barcodes are text, trimmed of surrounding whitespace and numeric `.0` artifacts while retaining leading zeros and original lengths. There is no GI_template, GCP, company ID, active_from, GPC conversion, or GI-column conversion. Descriptive input filenames are accepted.

Only populated outputs are created in `Output/<safe-ticket>/<source>_<timestamp>[_n]/`:

| Output | Filename | Product rows |
| --- | --- | --- |
| Ready | `MyGS1_Ready_<Count>_<TicketID>.xlsx` | No active issues; A:P only |
| Duplicate Data | `Duplicate Data_<Count>_<TicketID>.xlsx` | Duplicated English and/or Arabic descriptions |
| Empty Cells | `Empty Cells_<Count>_<TicketID>.xlsx` | Any missing required field |
| Duplicate GTINs | `Duplicate GTINs_<Count>_<TicketID>.xlsx` | All occurrences of duplicated barcodes |

Windows prohibits `*` in filenames, so underscores replace the requested asterisk separators. Count excludes template/example rows. Issue files append **Q: Issues** without shifting A:P. A row appears once per applicable category, with all category-specific reasons joined by `; `. A row with overlapping issues can appear in several issue files but never in ready output. No empty issue files are generated. When no products qualify, no ready file is written and the results/log explicitly report **zero ready products**. Exclusively reserved run folders protect previous results and source files from overwrites.

**Empty Cells** independently checks Brand Name English, Brand Name Arabic, Functional Name English, Functional Name Arabic, shared Net Content (J), and shared Unit Of Measures (K). Variants and all other columns are optional. Whitespace and cached empty formula results are blank; numeric zero is valid. Formulas without usable cached results require recalculation and saving in Excel; the literal `=""` is recognized as blank. Completely blank rows and metadata/examples are excluded, while partial products are retained.

**Duplicate Data** compares separate English and Arabic component tuples: brand, functional name, optional variant, shared quantity, shared unit. Only complete required components form a key. Comparison uses NFC normalization, trimmed/collapsed whitespace, English case folding, and equivalent numeric quantities without changing exported descriptions or quantities. Arabic letters, diacritics, numbers and punctuation remain meaningful. Matching is exact, not fuzzy. Every duplicate occurrence is flagged, regardless of GTIN. Both language reasons can appear together in one row.

**Duplicate GTINs** compares complete cleaned barcodes within each source workbook, ignores blank barcodes, preserves lengths/leading zeros, and never pads to 14 digits. All occurrences are exported even when descriptions differ.

**Exception** permits duplicate names and GTINs but always applies all six missing-field checks. Reprocessing any General issue file recomputes the three categories from current values; prior Q messages do not determine validation results. Summaries report per-reason counts, output paths, and the unique-row reconciliation: **source products = ready products + unique rows with active issues**. Issue-file counts must not be summed to calculate unique rejected rows.

```powershell
uv run --project src python src/main.py --batch --mode general --ticket-id 00042
uv run --project src python src/main.py 'Input\144 Items_mygs1.xlsx' --mode general --ticket-id 00042 --exception
```

Batch retains `--sheet <name>` for ambiguous sources and `--template <path>` as an explicit template override/recovery option. Progress, results and Open Output Folder remain available. MD/Gsync retain their existing conversion and separate issue-workbook behavior. Pharma requires its own reference and output-format selection.

### Source tracing and saved-file verification

General reads all actual worksheet rows, including hidden/filtered rows and records after intermediate blanks. Table ranges, active selections and previews do not limit parsing. Metadata/example detection is confined to the metadata band; a product note saying Examples does not discard preceding products. If multiple compatible sheets remain ambiguous, the dropdown displays the detected product count beside each sheet name.

The activity log reports the full input path, available and selected sheets, header/start rows, **Products read**, **Ready to upload**, **Unique products with issues**, and per-category counts. Each run writes `General_audit.json` alongside its Excel outputs. The audit identifies records by input path, worksheet and original row number, maps them to output rows, and records the source SHA-256. GTINs are never used as unique record identities.

After saving each workbook, General reopens it and verifies the product count, every A:P value, GTIN text, and issue details against the expected source rows. It enforces source = ready + unique rejected and verifies that issue files cover every rejected row. The source hash must remain unchanged. A failed verification is reported as a file error.

On 2026-09-27 the initial `Input/144 Items_mygs1.xlsx` was a Feedback-only example with one product. The complete source was then supplied at the same path: Barcodes contains **144** records, with headers on row 1 and products starting at row 6. Normal validation reconciled **144 = 36 ready + 108 unique rejected** (107 Duplicate Data, 1 Empty Cells, 0 Duplicate GTINs). Exception reconciled **144 = 143 ready + 1 rejected**. A synthetic 144-row source with gaps, hidden/filter rows, a stale table, and overlapping issues reconciled **137 + 7**, or **141 + 3** with Exception. See [the investigation report](tests/artifacts/general-investigation/20260927_173126/REPORT.md) for output paths and verification details.

## Setup and desktop

Requires Python 3.11+ with Tkinter and uv. The standard Windows Python installer includes Tkinter when Tcl/Tk is enabled. It is a standard-library component, not a pip dependency.

```powershell
Set-Location 'D:\pythonwork\Mygs1-Gsync Auto'
uv sync --project src --group dev
uv run --project src python src/main.py
```

Or double-click **`src\Run_Converter.bat`**. It finds its own directory, handles spaces, and launches the GUI without terminal navigation. From inside `src`, the shorter command remains supported:

```powershell
Set-Location 'D:\pythonwork\Mygs1-Gsync Auto\src'
uv run main.py
```

1. Attach Excel or CSV files using **Browse / Attach Files**. It opens Input initially and also supports other folders. Review the visible list; only attached files are processed. Remove Selected and Clear edit the list. Excel lock files beginning with `~$` are ignored.
2. Enter a **Ticket ID**. A nonblank value is required before Run is enabled. Leading zeros and the entered text are preserved. One Ticket ID applies to every file selected for that run.
3. Choose **General**, **Gsync** (default), **MD**, **Import**, or **Pharma**. For Import, select General or MD in its required selector. Pharma requires reference, output-format selection and mapping review. Exception permits duplicates only in workflows that support it; MD General and Import MD disable it. Then Run.
4. Review per-file source/GI-ready/unique-issue-row counts, generated paths, and the activity log. Select log text or result rows and press Ctrl+C to copy. Ctrl+A selects the log.
5. Use **Open Output Folder** to view the generated files.

Conversion uses one background worker; only the main thread updates widgets. File selection, mode, Exception, Ticket ID, and Run controls are disabled while processing. The Exception state is captured when Run starts and applies to every selected file. A file failure is reported and remaining files continue. Controls recover after completion or failure. Closing during a run asks you to wait.

## Batch commands

Process all `.xlsx` files in Input without opening the GUI:

```powershell
uv run --project src python src/main.py --batch --mode gsync --ticket-id 00035820
uv run --project src python src/main.py --batch --mode md --ticket-id 00035820
```

To allow duplicates for this batch only:

```powershell
uv run --project src python src/main.py --batch --mode gsync --ticket-id 00035820 --exception
uv run --project src python src/main.py --batch --mode md --ticket-id 00035820 --exception
```

Omit `--exception` to retain normal duplicate validation. Activity logs and completion summaries show **Exception: Enabled** or **Exception: Disabled**.

Single-file command, with an optional repeatable processing date:

```powershell
uv run --project src python src/main.py Input\69646.xlsx --mode md --ticket-id 00035820 --processing-date 2026-09-20
```

Ticket ID and company ID are independent: in this example the ticket is text `00035820`, while `companies_to_be_added` is text `69646` from the input filename. MD Gsync requires explicit Company IDs or an entirely numeric filename stem. Gsync accepts descriptive filenames with an explicit Company ID; General accepts descriptive filenames without a company ID. Digits are never extracted from descriptive filenames.

Optional overrides:

```powershell
uv run --project src python src/main.py --batch --mode md --ticket-id 00035820 --template 'src\Reference\MD Gysnc Sheet (1).xlsx'
uv run --project src python src/main.py --batch --mode gsync --ticket-id 00035820 --input-dir Input --output-dir Output --minimum-score 90 --minimum-lead 5
```

Other options: `--gpc`, `--processing-date YYYY-MM-DD`, and `--data-start-row` for a known nonstandard header boundary. Defaults are centralized in `src/converter/config.py` and derived from that module's location: Input/Output are siblings of src, and Reference is inside src. This works from the root, src, or another working directory. Explicit paths remain relative to the current directory; files elsewhere may also be attached in the GUI. No arguments launches the GUI; explicit input paths select CLI operation and require `--ticket-id`.

The project uv configuration points to `src\.cache\uv` using this installation's absolute path, so root and src launches use the same cache. If relocating the entire installation, update `cache-dir` in `src/pyproject.toml` or set `UV_CACHE_DIR`; the Windows launcher sets it from its own location. Application defaults continue to resolve dynamically without code changes. The environment is recreated in `src\.venv`, never moved from an old path.

Batch exits 0 when files are successfully processed, including issue-only results or empty templates. Exit status 1 indicates run/file errors, missing configuration or Ticket ID, or no input files. A zero exit code does not imply that any products qualified for GI export; consult the counts.

## Folders and reference files

Only these three visible folders remain at the project root (the root `.gitignore` and any Git metadata remain in their valid locations):

```text
Mygs1-Gsync Auto/
  Input/                         Production workbooks, unchanged
  Output/                        Existing and future generated results
  src/
    main.py
    Run_Converter.bat
    converter/                   Application modules and GUI
    Reference/                   GPC, templates, and unit lookups
      archive/root-copies/       Compared and preserved loose reference copies
    tests/
      fixtures/                  Original 35820.xlsx acceptance fixture
      artifacts/                 Previous QA/test-run folders, names retained
        reorganization/          Before/after user-data hashes and move records
    .cache/                      uv, pytest, and temporary workbook files
    .venv/                       Recreated Python environment
    tools/                       Reorganization script
    pyproject.toml
    uv.lock
    README.md
```

The `.cache` and `.venv` directories are **inside src**, not extra `src.cache` or `src.venv` folders beside it. Python bytecode stays inside src; the Windows launcher disables bytecode generation. Pytest cache and automatically allocated test directories live under `src\.cache\pytest`. Temporary workbooks use `src\.cache\tmp`, including when outputs are on another drive. Tests write only to isolated test directories, not production Input or Output. Archived QA folders are excluded from test discovery.

The app automatically creates `D:\pythonwork\Mygs1-Gsync Auto\Input` and `D:\pythonwork\Mygs1-Gsync Auto\Output`.

Place the following in `src\Reference`:

- `GPC as of May 2026 v20260520 GB.xlsx`: authoritative Schema BrickCode/BrickTitle lookup.
- `Gysnc Sheet.xlsx`: Gsync formatting and unit lookup.
- `MD Gysnc Sheet (1).xlsx`: preferred MD reference; `MD Gysnc Sheet .xlsx` is the fallback.

Mode templates are discovered in `src\Reference`. An explicit `--template` overrides discovery. If a mode template is unavailable, the log identifies the fallback to source-workbook formatting/unit lookups. Each mode's mapping rules remain explicit and independent. The app does not create a root Reference folder or src/Input or src/Output.

## Output layout

Each source file gets its own new run folder:

```text
Output/
  00035820/                               Ticket ID (safe filename form)
    69646_20260920_153000/                 Source stem + local run timestamp
      69646_MD_GI_Converted.xlsx          GI_template only, if GI-ready rows exist
      Duplicate GTIN_6_00035820.xlsx
      Duplicate English Name_4_00035820.xlsx
      Duplicate Arabic Name_3_00035820.xlsx
      No License_12_00035820.xlsx
      GPC Review_2_00035820.xlsx
```

Counts above are naming examples, not expected sample results. Issue filenames are `<Issue Name>_<Affected Row Count>_<Ticket ID>.xlsx`. Counts are affected product rows, not duplicate groups or template rows. Only populated issue workbooks are created. The successful GI workbook has exactly one sheet: `GI_template`.

Unsafe filename characters, reserved Windows names, trailing dots/spaces, and overlong components are handled when creating paths. The raw Ticket ID and original issue messages remain unchanged in memory, logs, and issue diagnostics. Different issues that sanitize to the same filename are given distinct timestamped names. Repeated source runs in the same second receive a numeric folder suffix. Existing files are never overwritten.

If every product has an issue, the app exports the issue workbooks and reports **No GI-ready products remain**; it does not create an empty successful GI file. An empty template reports **No product records found** and creates no product workbooks.

## Duplicate checks and issue collection

### Exception option

The **Exception** checkbox defaults to unchecked. Its helper text is: “Allow duplicate GTINs and product names. Other errors still apply.”

When enabled, automatic GTIN/English-name/Arabic-name duplicate checks do not create issues. Every duplicate row with no other issue remains in GI_template, in source order; rows are never deleted, merged, or deduplicated. No recognized duplicate-error workbooks are generated for that run. Other source issues and GPC Review still apply, and Ticket ID remains required. Pharma also permits duplicate exceptions while retaining other validation.

For existing source messages, only these complete labels are ignored: `Duplicate`, `Duplicate GTIN`, `Duplicate English Name`, and `Duplicate Arabic Name`. Matching ignores capitalization and extra whitespace. Mixed messages can use semicolons, commas, pipes, line breaks, plus signs, slashes, ampersands, or the word `and` as separators. Only exact duplicate-label components are removed; remaining components remain errors. For example, `Duplicate GTIN; No License` becomes the **No License** issue, while the original column A text is preserved in that error workbook. `Duplicate license validation failed` remains an error because it is not an exact duplicate label. Unfamiliar messages with no recognized component retain their original grouping.

Once recognized duplicate-only source messages are ignored, those rows undergo the normal GPC lookup; unresolved categories still go to GPC Review. Source values and original issue messages are never edited. Turning Exception off restores the original duplicate validation and source-message grouping for the next run. The following rules describe the default (Exception disabled) behavior.

All actual source rows in a workbook participate in the following checks, including rows already carrying source issues. Checks never span different workbooks. No deduplication drops records.

- **Duplicate GTIN:** compare the complete cleaned GTIN as text, preserving leading zeros and length. Integral numeric values and numeric `.0` artifacts are cleaned. Never pad to 14 digits. Ignore blank GTINs. Flag every occurrence, including the first.
- **Duplicate English Name:** compare final names generated by the selected mode. For comparison only, apply NFC Unicode normalization, trim/collapse whitespace, and casefold. Ignore empty names. Flag every occurrence.
- **Duplicate Arabic Name:** compare final Arabic names independently using NFC and whitespace cleanup. Preserve letters, diacritics, punctuation, numbers, and case. Ignore empty names. Flag every occurrence.

Generated names already include the quantity-plus-unit net-content component once. Comparison normalization never replaces the exported names. No fuzzy matching or word removal is used for duplicates.

Each row has an issue set containing its existing trimmed `# Issues Margin` message, all applicable duplicate issues, and GPC Review where applicable. Existing source issue text is treated as one issue; unfamiliar messages are not split. Existing source issues continue to bypass GPC lookup. Otherwise GPC is checked even when duplicate issues were found, so those rows may also have GPC Review. Any issue excludes the row from GI.

A row appears once in each applicable issue workbook, never twice within one issue workbook. Row identity is the full source path plus original source row number, not GTIN.

MD Gsync issue workbooks preserve the reference MyGS1 A:P header/example area, column order, source values and existing issue messages, styles, and widths. Source products begin below that area. GTINs are exported as cleaned text; original SKU whitespace remains in issue A:P, while GI SKUs are trimmed. Gsync issue workbooks instead preserve the actual source columns and values, including unmapped columns and original identifier formats, as described below.

MD Gsync diagnostics appended after P include Source Row, Detected Issues, Generated English Name, Generated Arabic Name, Duplicate Group Size, Source File, raw Ticket ID, and separate GTIN/English/Arabic group sizes. GPC Review additionally includes its reason and up to three unconfirmed title/code/score suggestions. No formulas or broken external links are exported.

## Reconciliation

The GUI and log show Ticket ID, source count, GI-ready count, unique rows with issues, each issue's affected-row count, and generated paths.

**Source products = GI-ready products + unique source rows with issues.**

Do not sum issue-workbook counts to calculate rejected products: one source row may appear in several issue workbooks. Products are neither lost nor silently merged.

## Preserved mapping rules

MD Gsync reads only Original Sheet. Gsync uses the flexible-input workflow below. Header aliases and recognized metadata/example bands are excluded. Trailing empty/formula-only rows do not become products. Missing formula caches in populated records produce a cell-specific error; unused formula-only rows with unavailable caches generate an explicit warning.

Both modes retain the exact 24-column GI schema, fixed text GCP `622301170`, assigned company ID, one fixed real processing date, and text `translated = 0`. Keep GTIN/SKU/URL capitalization intact. Leave discontinued_at, supplier_code, acid, companies_to_be_removed, and product_type blank. Product Status does not filter products. No new check-digit, license, language, or missing-field validation is introduced.

## Gsync flexible input

Gsync reads the selected source workbook directly. Worksheet names, column order, header row and optional columns may vary. Header detection scans beyond the first 30 rows; recognized metadata/example bands are excluded. Actual products include hidden/filtered rows, partially populated records and records after blank gaps. Supporting lookup sheets and GI output sheets are excluded. Multiple populated candidate sheets require the GUI worksheet dropdown (with counts) or `--sheet`; sheets are never silently combined. A standard workbook containing populated Original Sheet and Issues Sheet also requires selection.

Headers use exact normalized names, approved aliases, conservative fuzzy matching, then explicit confirmation. Aliases include EAN, English Brand, English Functional Name, UOM, Part Number, GPC code and GPC title. Ambiguous Name, Description, Size and Code headers are not guessed. Full descriptions are never automatically split. The GUI mapping panel shows canonical fields, selected columns, samples, methods and confidence. Correct assignments with dropdowns, leave optional fields unmapped, and choose **Confirm and save profile** to reuse the layout. Mapped blank values remain distinct from absent columns in the audit. Missing General-mode mandatory values do not introduce errors in Gsync.

Load a saved JSON through **Mapping profile** or `--mapping-profile`. Profiles contain a version, the ordered normalized header structure, canonical field indices mapped to one-based source columns (or null), and an optional quantity parsing rule. They are rejected when the header structure changes. New unresolved layouts fail clearly in batch mode until confirmed in the GUI. Profiles never contain product data. Explicit `number_then_unit` parsing accepts a numeric quantity followed by whitespace and its unit; an already populated unit must agree. Unconfirmed or conflicting combined quantities go to Mapping Review after mapping confirmation, never to a doubled-unit GI value.

Company ID precedence is per-file override, default Company ID, then numeric filename stem. IDs retain leading zeros and multiple IDs are exported as one comma-separated text value in `companies_to_be_added`. Empty list items and nonnumeric IDs are rejected. Ticket ID is never substituted. The activity log and Mapping_audit.json display the assigned company, worksheet, header, first product row, counts, source identities and output locations.

GPC titles use the bilingual dropdown resolution described below, followed by exact authoritative title/code verification. Numeric GPC codes must exist exactly in the authoritative code set; numeric codes are never fuzzy matched. GI output retains all 24 columns and existing description title case, name assembly, unit translation, optional blanks, duplicate checks and Exception behavior. Canonical unit/country wording retains the reference's case. GTIN text retains its digit length and leading zeros without padding to 14 digits. MD Gsync, MD General, General and Pharma retain their own input and validation rules.

Gsync issue exports retain the actual source column order, headers/metadata, values, styles and widths. Diagnostics begin after the last actual source column: **Source Worksheet, Source Row, Detected Issues, Source File, Ticket ID, Review Details, Reference Mapping Diagnostics**. GPC review details include reasons and unconfirmed title/code/score suggestions. The final column holds structured JSON for every mapped field on that row, including multiple failures. Formula cells are exported as cached values; unavailable caches in populated records require source recalculation. Each source row appears once in each applicable issue file, and no active-issue row enters GI. Existing affected-count/Ticket filenames and collision-safe run folders remain in use. All saved values and counts are reopened and verified; the source hash must remain unchanged.

### Shared bilingual dropdown resolution (inspected GI references)

The configured `Gysnc Sheet.xlsx` supplies the canonical labels. The inspected tables have headers on row 1:

| Worksheet | English label | Arabic label | Code | Data rows |
| --- | --- | --- | --- | --- |
| UnitOfMeasure DropDown Values | A: UnitOfMeasure English | B: UnitOfMeasure Arabic | C: UnitOfMeasure Code | 210 |
| GPC DropDown Values | A: GPC English | B: GPC Arabic (empty in this reference) | C: GPC code | 5,297 |
| countries DeopDownValues | A: country name Enaglish | B: country name Arabic | C: unlabeled two-letter country codes | 247 |

Columns are located by headers, including the actual `Enaglish` typo; reordering is supported. Only the inspected legacy country A/B layout enables its unlabeled C code column, after validating every populated code as two uppercase letters. Identical entries are deduplicated. Conflicting canonical labels, translations or codes require review rather than silently overwriting each other.

Because the configured GPC Arabic column is empty, `Reference/Upload Mygs1.xlsx` is an explicit supplementary translation source (5,294 GPC rows). Its Arabic labels are joined to the configured GPC table by full GPC code present in the authoritative Schema, never by worksheet row position. Canonical English remains the configured dropdown label. Missing supplemental translations are not invented. Reference paths and column provenance are recorded in `Mapping_audit.json`. A canonical GPC title must resolve exactly to one matching BrickCode in the authoritative Schema; incompatible/stale dropdown entries go to GPC Review.

For each field the order is **Exact English → Exact Arabic → Alias → Fuzzy → Review**. Comparison uses NFKC, collapsed whitespace, English case folding, and Arabic diacritic/tatweel/Alef normalization; original source values and unrelated descriptions are preserved. Approved aliases live in `converter/dropdowns.py`, including Pc/Pcs/Pece and قطعة/قطعه to the existing Piece entry, and السعودية/KSA to Saudi Arabia. Reference codes are accepted only when linked to their own rows. Alias targets absent from the reference are not fabricated.

Nearest candidates are calculated even for exact matches. Fuzzy acceptance requires a default **90/100** and a **5-point margin over a different canonical entry**, with up to three suggestions retained. Short abbreviations require exact/approved mappings. Unit scales, dimensions, count types, meaningful numbers, GPC qualifiers and country distinctions are protected. Whole-string matching is used; no token-subset or substring matching. No quantity conversion occurs. Accepted unit labels are inserted once into net content; Arabic net content uses only the reference's paired Arabic wording. Blank values follow each workflow's required-field rules; the existing GI missing-GPC review rule remains in effect.

Country lists use **semicolon (`;`)** separators. There was no previous country-list parser. Each component is resolved independently; commas and other punctuation inside reference country names are preserved. Unknown separators or unreliable values require review. Exception permits duplicates as before but never permits unresolved reference mappings. All implemented workflows share reference resolution while keeping their distinct validation/output adapters, including Pharma.

Configure thresholds with `--unit-minimum-score 90 --unit-minimum-lead 5`, `--minimum-score 90 --minimum-lead 5` (GPC), and `--country-minimum-score 90 --country-minimum-lead 5`. Header thresholds remain independent. Reference indexes and match caches are loaded once per configured batch run. Existing `openpyxl>=3.1.5,<4` and `rapidfuzz>=3.14,<4` dependencies provide the required features; no new dependency is needed.

The run audit records worksheet/row, original value, canonical English, paired Arabic, code, method, score, margin, status/reason and nearest suggestions. Logs report Exact English, Exact Arabic, Alias, Fuzzy and Unresolved counts separately from ready/rejected row counts. Audit columns never enter GI_template.

Verified 2026-09-28 against `Input/3623.xlsx`, `Barcodes`, header 1, products starting row 2: **28 read = 24 ready + 4 unique rejected**. There were 28 Exact Arabic unit matches (`قطعه → Piece`), 28 Exact English country matches, and 28 fuzzy Arabic GPC corrections (`الثلاجة/الفريزر (المجمدة → Refrigerator/Freezers`, code `10003695`, score 97.96, margin 31.29). No unresolved mappings. Duplicate English/Arabic names overlap on rows 8/28; duplicate GTINs affect rows 13/18. Output is under `Output/VERIFY_DROPDOWNS/3623_20260928_000957`; saved values/counts and unchanged source SHA-256 were verified.

Run from the project directory:

```powershell
uv run --project src python src/main.py --batch --mode gsync --ticket-id T123
uv run --project src python src/main.py --batch --mode gsync --ticket-id T123 --sheet "Inventory" --company-id 00042 --mapping-profile "C:\Mappings\supplier.json"
uv run --project src python src/main.py "Input\35820.xlsx" --mode gsync --ticket-id T123 --sheet "Original Sheet"
```

Verified flexible-input run (2026-09-27): `Input/29418.xlsx`, its sole worksheet `Sheet1`, header row 1, actual product rows 6 and 7, assigned company 29418: **2 read = 2 GI-ready + 0 rejected**. Saved output: `Output/VERIFY_FLEXIBLE/29418_20260927_233714/29418_Gsync_GI_Converted.xlsx`; the adjacent audit confirms saved values and unchanged source SHA-256. The synthetic 144-product test reconciles **139 ready + 5 unique rejected** (overlapping duplicate categories), or **143 ready + 1 GPC rejection** with Exception enabled. The current real source contains two products, not 144; no absent records are fabricated.

| Field | Gsync | MD |
|---|---|---|
| English brand/function/variant | Trim and title-case | Trim and preserve capitalization/model identifiers |
| English name | Join cleaned components + net content | Same components without title-casing descriptions |
| Arabic components | Trim and preserve source text | Same |
| Arabic name | Join available Arabic components | Blank if Arabic functional name is blank; otherwise join |
| English net content and target market | TRIM/PROPER | TRIM/PROPER |

Blank variants are allowed. Names skip blank components and preserve repeated brand words and embedded SKU-like suffixes. Unit translations use reference wording; missing translations leave Arabic net content blank with a warning, not an invented translation or new issue.

GPC matching still loads distinct authoritative BrickCode/BrickTitle pairs once per run, normalizes comparison keys, tries unique exact matches, and then uses full-string RapidFuzz ratio with configurable minimum 90 and a 5-point lead over the next distinct BrickCode. Ties/conflicts and meaningful number or powered/non-powered differences are unresolved. Repeated GPC names are cached. Accepted codes are BrickCodes only.

## GTK issue export

Language issue files use short field-specific labels: `Eng Charc in Brnd Arab`,
`Eng Charc in Func Arab`, and `Eng Charc in Vrnt Arab`. Full field names and
detected English text remain in the Issues column and audit. An English word in
the Arabic brand does not also generate a redundant Brand Language Review file;
independent problems in the English brand still require review. Generated GI
Arabic names do not create another issue for an already flagged source component.

Open **Issue GTK → 2. Collect GTK Errors**, select the GTK output and the original
input workbook, then choose an output folder. Each issue gets a separate Excel
file using the MyGS1 product template, named **Issue_MyGS1_Count_Ticket.xlsx**,
for example **Inactive_MyGS1_4_115174.xlsx**. Each file has one product worksheet
named for its issue and retains the supporting lookup sheets. Combined issues
remain in column Q. Products with multiple issues appear once in each applicable file.
Product details come from the original input; mapping and worksheet
selection can be confirmed when needed.

The export includes **Invalid check digit**, **Inactive**, **No license** (explicit
unsupported-number errors or missing licence details), and other validation
messages. Unassigned-only products are excluded. GTINs match across 13/14-digit
representations; each affected GTIN appears once per applicable issue file. Missing or duplicate source
matches stop export with an explanation. Proposed check-digit corrections are
never substituted for the original GTIN. Source files and existing exports are
preserved. The first menu option retains the existing MyGS1 issue review.

## Tests and sample results

```powershell
uv run --project src python -m pytest -c src/pyproject.toml src/tests -q
uv run --project src python src/main.py src/tests/fixtures/35820.xlsx --mode gsync --ticket-id TEST-35820 --processing-date 2026-09-20 --output-dir src/.cache/manual-output
```

From inside src, use `uv run pytest -q`. The test configuration assigns a fresh directory under src/.cache for each run and never removes previous user outputs.

Tests cover Ticket ID requirements and leading zeros, every duplicate occurrence, independent name checks, NFC/whitespace behavior, blank names/GTINs, overlapping issues, source-row identity, company ID separation, mode isolation, preserved formatting/values, separate output files, filename safety, repeated runs, selected-file isolation, background GUI behavior, and GPC outcomes.

The original sample is now `src/tests/fixtures/35820.xlsx`; the differing production Input copy remains untouched. Duplicate expectations are independently recomputed in tests; the previous 498 eligible rows are not hardcoded as the new outcome.

Recalculated original Gsync sample: **523 source products = 0 GI-ready + 523 unique rows with issues**. Duplicate Arabic Name affects **522 rows**. Existing issues remain **12 No License**, **7 Duplicate**, and **6 Invalid Check**. No new duplicate GTIN or English-name groups were found, and GPC Review is zero. The issue counts overlap. Four issue workbooks are produced, with no empty GI workbook. The 9,477 trailing formula-only rows with unavailable caches are still reported and excluded.

With **Exception enabled**, the same original sample reconciles as **523 = 505 GI-ready + 18 unique rows with issues**: 12 No License and 6 Invalid Check. All 505 GPC lookups are exact. The seven existing `Duplicate` source messages and duplicate-name validation no longer reject records. No duplicate-error workbooks are generated. The post-reorganization regression run passed **63 tests**; two actual MD-reference tests skipped because those files are unavailable. Root/src launch commands and actual GUI startup were checked. SHA256 comparisons confirmed all five existing production Input/Output files remained unchanged during reorganization; the records are in `src/tests/artifacts/reorganization`.

MD behavioral fixtures are synthetic. Neither MD reference workbook was available during implementation; direct inspection of its formulas and actual empty-template verification remain pending. Those reference-specific tests skip until supplied. Hidden real Tk windows exercise the UI and worker lifecycle; manual Excel visual inspection remains unverified because the available workbook renderer did not generate previews.

Implementation: `converter/gui.py` owns UI, `runner.py` owns shared orchestration, `modes/` owns mappings, `issues.py` owns duplicate grouping, `paths.py` owns safe paths, and parsing/GPC/unit/export modules remain shared.
# Pharma

Pharma retains independent validation and now follows the automatic GTIN routing described above. Select **Pharma**, attach product workbooks, enter Ticket ID, and configure compatible destination references. **Review Pharma mapping** remains available for explicit drug-field assignments. Missing configuration holds the affected destination rows while allowing other destinations to finish.

The registered layout has 22 columns including Drug Registration Number and Drug Registration Date. Its default reference is `Pharma Upload Template.xlsx` with `Products-with-Barcode-Pharma.xlsx` as the fallback. Under Registration uses `Products-with-Barcode-Exporter-UnderCreation.xlsx` with 20 columns. Its four Pharma headers are Product Type, Dosage Form, Pack Info English and Pack Info Arabic. The headers can be reordered. Blank registration values in a registered sheet do not change its layout. Mixed batches produce separate MyGS1 Ready files.

### Review dropdown matches

In Pharma mode, choose **Run Conversion**. The desktop app opens a separate window for each workbook with unresolved or fuzzy matches. Confirm product types first so each dosage list uses the correct category. Compare the original with ranked reference values or type part of a value in **Search reference**. Similarity measures spelling only. Check administration route, strength, release and formulation before applying a dosage change.

Select a suggestion and use **Approve selected** for highlighted GTINs or **Approve group** for all items in that group. Use **Hold group** to keep the originals for correction. **Cancel run** discards staged decisions. **Confirm & generate** leaves unresolved items in review and revalidates the products. The source file is unchanged. Decisions apply to this run only and appear in `Pharma_Matching_Audit_<ticket>.xlsx`. Unattended batch runs leave proposed matches unresolved.

Upload output preserves reference metadata, formatting, dropdowns (including restored Excel extended validations), named ranges, and supporting sheets. It does not require Company ID. GI output uses the existing 24 columns, fixed GCP, processing date, translated value, text GTINs, explicit Pharma components, and blank optional fields. Explicit Company IDs (including comma-separated lists) override numeric filenames; without an explicit value, a numeric filename supplies Company ID. Ticket ID never supplies Company ID.

Canonical source fields support conservative header detection, confirmed JSON profiles, and GUI mapping review. Trade Name English/Arabic explicitly map to the brand fields. Additional drug registration, product type, dosage, and pack fields use unique exact reference headers or confirmed Pharma mappings. A batch JSON mapping profile can include `pharma_columns`, mapping each additional field name to its one-based source column. Full descriptions are never split into medicine components. Missing mandatory source columns stop that file with a mapping explanation; missing mandatory values reject the affected rows. Required fields come from the selected reference, rather than MD/General defaults. GTIN/quantity, registration date/number, declared length limits, Type/status, and available product-type/dosage lists are validated. Additional regulatory acceptance rules are outside this converter's verified scope.

UOM, GPC, and country values use the shared conservative reference service. Duplicate descriptions are checked across destinations; empty/incomplete language keys are ignored. Exception permits duplicate groups while keeping other errors active. Issues use the destination-specific filenames and diagnostics described above. Ready and unique rejected counts reconcile to products read, including hidden/filtered rows and rows after blanks. Per-ticket run folders include `routing_audit.json`; failures do not prevent later selected files from running.

Example batch command (replace the reference with your confirmed Pharma template):

```powershell
python main.py --batch --mode pharma --ticket-id 00042 --template "Reference/Pharma Upload Template.xlsx" --import-template "Reference/Pharma Import Template.xlsx" --company-id 00123
```

GTINs choose the 20- or 22-column upload, 24-column GI, or compatible barcode-free Pharma Import route. `--sheet`, `--mapping-profile`, and `--data-start-row` resolve source selection explicitly in batch mode. Synthetic tests use the available Pharma example layout and a structurally compatible synthetic Import reference; passing them does not establish acceptance by a live Pharma upload service.

Pharma GI routing uses the Gsync/GI reference and the Pharma base fields through Product Status. Trade Name English/Arabic map to GI brand names. Pharma-only fields after Product Status are not mapped to GI and do not impose upload-only validation on GI products. Pharma upload/import retain their Pharma templates and validations.

In MyGS1 Issue Review, `Product barcode not existed in database` is an Upload action, not an error. Each listed GTIN is matched to the submitted Ready sheet and included in `Upload_<count>.xlsx`, preserving that section's original worksheet name and columns. This applies to General, MD and Pharma. Products with another genuine error remain in the Errors file. Upload-only reports create no empty Errors file; counts use matched products rather than the report's Invalid Lines header.

General, Gsync and General Import remove repeated brand phrases from Functional Name in English and Arabic before Variant cleanup and name assembly. Exact whole phrases and conservative one-character brand typos (for example `Tri Pro` against `TRIO PRO`) are removed; plausible less-certain matches remain unchanged and receive Brand Functional Review. MD, MD Import and Pharma retain their existing descriptions.

Shared row detection recognizes multi-cell template description/instruction signatures even when the first-column metadata labels are blank or the product worksheet is renamed. Conversion and GTK review skip those rows, mandatory flags and designated template examples, preserving real products and their original Excel row numbers. Unrecognized invalid product GTINs remain errors.

Only MD products require Variant English. Blank or whitespace-only values produce **Variant English is Needed** and are excluded from Ready output, including MD Import and GI routing. Exception does not bypass this MD requirement; Pharma, General and Gsync do not apply this rule.

Opening and mapping previews reuse a single workbook load for value-only inputs; formula workbooks still load saved calculation values separately. Repeated header normalization and semantic matching use bounded caches without changing matching thresholds or validation rules.
