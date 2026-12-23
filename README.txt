MyGS1 / Gsync Excel export fix

INSTALLATION
1. Close the converter.
2. Back up D:\pythonwork\Mygs1-Gsync Auto\src\converter\routing.py and export.py.
3. Extract this ZIP to a temporary folder.
4. Copy the included src folder into D:\pythonwork\Mygs1-Gsync Auto, merging folders and replacing the two Python files. Do not delete your existing src folder, references or virtual environment.
5. Launch your application normally and repeat the conversion.
The src/tests file is an automated regression test; it is not needed to launch the app.
No dependency changes are required.

CONFIRMED CAUSE
Reproduced IndexError in openpyxl/styles/stylesheet.py while saving an issue workbook: wb._alignments[style.alignmentId]. The source exporter copied raw _style IDs across independent workbooks. The new workbook did not contain the referenced style records. Saving directly to the final filename left a partial XLSX package.

CHANGES
- Register style components in the destination workbook instead of copying raw workbook-specific IDs; also handle column/row dimension styles copied across workbooks.
- All three automatic-routing exporters save to a temporary file beside the destination, reopen and verify product values/counts and diagnostic counts, then publish via os.replace. On failure, remove the temporary file and retain any previous final output.
- Per-file failures log the full traceback in the activity log and terminal, while retaining the concise error in the results table and continuing the batch.
- Existing mapping, routing and duplicate rules remain in place.

VALIDATION
- Reproduced the original failure using the supplied input and reference templates.
- Re-ran MD Gsync, Ticket 114388, Exception disabled: 2406 input products = 150 GI ready + 2256 rejected duplicate-data products.
- Duplicate GTIN report contains 2 rows, already included in the 2256 rejected total; do not add issue counts together.
- All three regenerated workbooks reopened successfully with openpyxl, including normal style loading; row identities and output values reconciled; source hash unchanged.
- Existing routing suite: 25 passed, 1 skipped (desktop-dependent check).
- New regression suite: 6 passed (style preservation, save/verification failure cleanup, prior-file protection, traceback logging and batch continuation).
- Windows GUI and Microsoft Excel itself were not available for interactive testing.

REGENERATED OUTPUTS
The Results folder contains new exports created from 69535(1).xlsx using your references. Company ID 69535 was explicitly supplied to preserve the original numeric filename's company ID despite the attachment suffix (1). Processing date is 2026-11-02. These are regenerated files, not a repair of the incomplete archive. The 2256 duplicate-data records remain flagged by your current business rules.
The openpyxl Data Validation extension warning is separate from the crash; this fix does not claim that every unsupported Excel extension is preserved.
