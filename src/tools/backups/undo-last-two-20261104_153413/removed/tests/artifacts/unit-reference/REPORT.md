# Unit of Measure investigation

The supplied 36450.xlsx has one product on Barcodes row 6. Headers map exactly.
Medical Devices resolves to 10005844 and Egypt to EG. Quantity remains 1.

The supplied issue workbook and routing_audit.json establish that Box was held
for review with a score of 57.14, suggesting Book (D63) and Base box (BB).
The active src/Reference/Gysnc Sheet.xlsx unit sheet contains Base box (BB),
Book (D63) and Piece (H87); it contains no Box and no approved equivalent for it.
The input's own unit dropdown has the same relevant English/code entries.

## Available history

No Git repository was found in the application or source directory. The available
src.zip snapshot contains dropdowns.py dated 2026-09-28 and units.py dated
2026-09-27. Both match the pre-change files after newline normalization. Neither
contains a Box alias. Its active and archived root-copy Gysnc references have
the same relevant entries and no Box. The root-level current reference also
has those entries. changes.patch concerns export style copying, not units.
Thus this history does not establish a prior successful, business-approved Box
mapping or a different valid canonical destination. No alias was invented.

## Fix

- Keep header and product-row detection unchanged.
- Resolve exact canonical English, exact reference code, exact approved Arabic,
  approved alias, then conservative fuzzy matches. Preserve global thresholds.
- Recognize complete unit words such as Box rather than labelling every short
  value an abbreviation. Missing packaging/count words require an actual
  approved equivalent; similarity alone cannot substitute another unit.
- Retain existing aliases only when their targets exist unambiguously in the
  active destination reference. The legacy UnitLookup now uses the same resolver.
- Keep the issue category Mapping Review for existing counts and filenames,
  but display `Unit of Measure not in reference: Box` in the first Issue column.
  Keep original source data and detailed diagnostics in the audit sheets/JSON.
- Audit reference file and sheets, original value, canonical result (null when
  rejected), method, score, rejection reason and additional rejection detail.

The corrected actual-input run is under the adjacent Output directory.
Box remains unchanged and blocked. It can be accepted automatically only after
a valid Box entry or a business-approved alias/equivalent with a valid target
is configured. Base box, Book and Piece were not substituted.

## Verification

Final affected-workflow run: 136 passed, 1 failed. The failed test is
`test_pharma.py::test_available_example_excludes_metadata`: the current Pharma
example workbook is detected as one row instead of the expected empty template.
An isolated repeat using units.py and dropdowns.py loaded directly from src.zip
produced the same failure. It is an existing ingestion/example-count issue,
not introduced by this unit-mapping change. Header/row detection was deliberately
left untouched as requested.

Passing coverage includes exact Box, simulated explicitly approved Box alias,
missing alias targets, Box never becoming Book/Base box/Piece even at a zero
test threshold, precedence/conflict safeguards, Pc/Pcs/Pece and Arabic aliases,
the supplied issue/audit evidence, the real MD row/GPC/country mappings, all
shared reference workflows, Import, other Pharma tests, routing and safe exports.

Changed production files: converter/dropdowns.py, converter/units.py and
converter/routing.py. Added tests/test_unit_reference_regression.py and copies
of the supplied issue workbook and audit under tests/fixtures/unit-reference.
