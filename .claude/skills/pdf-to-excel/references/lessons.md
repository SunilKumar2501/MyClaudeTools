# Lessons learned (why the scripts are built this way)

From the first conversion (IOB REP27 statements, 2026-12-03, 5,730 rows, independently verified 0 mismatches) and
building/testing this toolkit.

## Extraction
- Plain `extract_text()` loses which column a number sits in (Debit vs Credit). Always use character x-positions.
- Monospaced reports: fit `x0 = origin + pitch*col` by least squares over all body characters; the char width alone
  (3.66) is not the true pitch (3.6591) and drifts by a column after ~100 chars. Reconstructing lines on the grid
  reproduces internal spacing exactly (e.g. `UPI/…/CR/  RAM` with two spaces).
- Browser-printed PDFs add header/footer lines in a different font size ("Transaction Details Page x of N", URL);
  they are non-grid lines and must be explicitly skipped, not silently dropped.
- Bank "Brought Forward"/"Total" lines use different column offsets than data rows — capture them with their own
  fixed-width regex. In Indian bank registers their debit/credit totals INCLUDE the opening balance.
- Right-aligned IDs (e.g. tran ids `  IB4745`) have variable leading spaces; strip them.
- Two engines (pdfplumber/pdfminer and PyMuPDF) agreeing cell-for-cell is a cheap, strong check; pypdfium2 is the
  third, reserved for the independent auditor.

## Excel output
- Conditional-formatting number formats are NOT reliable for display (ignored by CSV export and some viewers): a DR
  balance showed as `-12,995.56CR`. Use a plain per-cell number format instead.
- Excel custom-format conditions `[<…]` suppress the automatic minus sign, `[>…]` and the "else" section do not.
  The generated per-cell formats avoid conditions entirely: digits as `0`, commas as literal `\,`, two identical
  sections (section 2 never adds a minus).
- Indian lakh/crore grouping cannot be done with a single unconditional format for all magnitudes; per-cell
  formats built from the printed string solve it exactly.
- openpyxl turns strings starting with `=` into formulas: set `cell.data_type = "s"` for text.
- Account numbers / ref numbers with leading zeros must be text (`@` format), never numbers.
- Keep SUM formulas wrapped in ROUND(…, decimals) to avoid float noise (6228316.900000001).

## Running Excel from automation (Windows)
- LibreOffice-based recalc scripts do not work here (Unix sockets); use Excel via COM.
- `Worksheet.Copy()` + `SaveAs(..., CSV)` intermittently blocks forever on an invisible prompt (copying formula
  sheets creates external links; it also hung on data-only sheets inside a script). Reading `Cell.Text` per cell in
  a background job is slower (~150 cells/s) but reliable. Widen columns in memory first or `.Text` returns `####`.
- `foreach` over COM collections can hang Windows PowerShell 5.1 — index the collection.
- Kill the hidden Excel process BEFORE `Stop-Job`, or `Stop-Job` blocks on the stuck COM call. Only kill Excel
  processes with an empty window title that the script started — the user's own Excel has a title.
- Launching the .ps1 through bash (`powershell -File …`) hung; run it from the PowerShell tool.
- PowerShell variable names are case-insensitive: `$s = …` silently overwrote `$S` (a path) and broke a run.
- If the user has the target workbook open, Windows refuses the overwrite: build elsewhere, ask them to close it.
- `python -I` ignores PYTHONIOENCODING and the Windows console is cp1252, so printing ₹ crashed; every script
  reconfigures stdout/stderr to UTF-8.

## Verification
- The display check (Excel's own rendered text vs the printed string, every cell) is what caught the CR/DR bug —
  never skip it, and never compare only underlying values.
- Visual subagents at 200 dpi with pages cut into 3–4 overlapping strips read 6-pt monospaced text reliably;
  ~12 pages per agent keeps each within budget (~150–200k tokens per agent).
- Give the independent auditor no spec/scripts and require a different extraction engine.

## HPGB mPassbook (2026-12-07, 6 monthly PDFs -> one workbook, 1,223 rows)
- PDFs were password-protected (password = account number): ask the user; decrypt only the scratch copy (enc.pdf -> src.pdf).
- The text layer had real space characters narrower than the 0.25*size gap rule, so words fused
  ("CONSTRUCTIONLIMITED"). pdflines now attaches explicit space chars to their line and splits words on them
  (grid mode ignores them). Both engines agree after the change.
- Single "Amount" + "Type" (DR/CR) columns, rows newest first: running_balance "signed" + "order": "newest_first".
  Monthly statements chain: each month's derived opening = previous month's printed closing -> a continuity MATCH line
  on the Summary proves the otherwise unproven oldest row of every month but the first.
- Centred, width-wrapped cells: Remarks wrap at spaces (space dropped), after hyphens, or mid-token; the join cannot
  be reconstructed without guessing, so the printed line break is kept in the cell (join "
", wrap_text on).
  Amounts can wrap too ("2,193,048.0" / "0") -> column "wrap": true, join "".
- Several PDFs -> one workbook: build_xlsx with several --table; signed tables get ONE consolidated Monthly Summary.
- visual_pack shows in-cell line breaks as a visible marker so listing lines stay one per row.
- Visual auditors caught collapsed DOUBLE spaces (33 Remarks cells): words_of now records the run of space chars
  before each word (4th field) and lines/cells are rebuilt with that exact run. A header line then showed its
  padding ("Pin:      175001") - meta regexes should use \s+ after labels.

## SBI account statement (2026-12-08, 21 pages, 149 rows)
- Password-protected: decrypted the scratch copy with PyMuPDF (authenticate + save without encryption).
- Dates printed "1 Nov" / "2026" over two lines: date columns with "wrap": true, join " ".
- Day printed WITHOUT leading zero: the display gate caught "01 Nov 2026" vs "1 Nov 2026". cellfmt now supports
  `%-d` / `%-m` (Excel `d` / `m`) and parse_date requires an exact round trip for them.
- Statement notes ">150 entries; remaining in Pending Statement link": no closing/total line, the PDF ends mid-month
  - capture the Request ID in meta and tell the user the PDF is incomplete.

## HPGB add-on months (2026-12-08: Apr + May added -> Apr-Nov workbook, 1,701 rows)
- Adding months = re-extract every month with the saved spec, rebuild with all --table args in date order, then
  re-apply any post-build step the user asked for earlier (here add_mode.py "Payment Mode" column G, kept in the
  previous session's scratchpad). Regression-compare the old months' sheets cell-for-cell with the delivered file.
- verify_display flags a user-requested added column as "header != / values beyond the PDF columns"; that is
  expected - confirm the only failures are that column and every PDF cell shows 0 mismatches.
- New Remarks shapes stopped add_mode (by design): IMPS-REV/, NRTGS/, ATM ANNUAL CHARGES -> rules extended.
