---
name: pdf-to-excel
description: Convert tables in text-based PDFs (bank statements, ledgers, registers, invoices, reports) into Excel with exact, cell-for-cell accuracy and MAXIMUM verification on every run (two extraction engines, arithmetic proofs, Excel display check, independent text-auditor + page-by-page visual subagents). Use whenever the user asks to convert / transfer / extract PDF data or tables to Excel/xlsx/spreadsheet, especially financial data. Not for scanned/image-only PDFs.
---

# PDF → Excel (exact transfer, maximum verification)

Owner's standing requirements (confirmed 2026-12-03 — do not re-ask):
- **Any text-based PDF with tables.** Scanned/image-only PDFs are OUT OF SCOPE: stop and tell the user.
- **Maximum verification on EVERY run, no light mode** — all gates below, including subagents covering every page.
- **Output**: data sheet(s) that MIRROR the PDF (same column headers, same order, nothing added — no S.No / page /
  helper / check columns) + `Summary` (reconciliation vs printed totals, as live formulas) + `Monthly Summary`
  when the table has a date column and amounts. Saved **next to the source PDF**.
- Every cell must DISPLAY in Excel exactly as printed: leading zeros, Indian lakh grouping (1,01,000.00), CR/DR
  suffixes, parentheses, dates. Balances that print with DR are stored negative but display "…DR".

Scripts live in `~/.claude/skills/pdf-to-excel/scripts/` (call it `$SK`). Python 3 with pdfplumber, PyMuPDF (fitz),
pypdfium2, openpyxl. Windows + Microsoft Excel for the recalc/display step.

## Safety & hygiene (always)
- Copy each PDF into its own fresh folder in the scratchpad (`<scratch>/p2x/<stem>/src.pdf`); work there.
- Run every Python script as `python -I "$SK/scripts/<script>.py" ...` with absolute paths as arguments.
- Run `excel_finalize.ps1` from the **PowerShell tool** (not via bash — it can hang there). Run steps
  sequentially; never in parallel with a step that produces its input.
- Never overwrite an existing file next to the PDF that this session did not create without asking. If the target
  is open in Excel (`excel_finalize.ps1` exits 3, or a `~$<name>.xlsx` lock + Excel window title), ask the user to
  close it — never close their Excel.

## Workflow — every gate must pass before the next

**1. Probe.** `python -I $SK/scripts/pdflines.py probe <pdf>`
   - Any page with no text layer → STOP: "scanned PDF, out of scope".
   - `grid fit` with mono_share≈1 and on_grid_share≈1 → **grid mode** (monospaced report, char columns).
     Otherwise → **words mode** (x-coordinate column ranges).
   - `pdflines.py dump <pdf> <lines.txt>` for the full line list; `pdflines.py words <pdf> --pages 1-2` for word
     x-positions (words mode). Survey every distinct non-row line shape, e.g.
     `cut -c6- lines.txt | grep -vE '<row regex>' | sed -E 's/[0-9]/9/g' | sort | uniq -c | sort -rn`.

**2. Write the spec** (`<work>/spec.json`) — format in `references/spec-format.md`; worked examples in
   `references/examples/` (`iob_rep27.spec.json` = grid mode with opening/brought-forward/total lines;
   `hpscb_statement_words.spec.json` = words mode with wrapped descriptions). Column names = the PDF's header
   text exactly. Configure every arithmetic relationship the PDF offers (running balance, exactly-one-of Dr/Cr,
   opening balance, brought-forward / page / grand totals) — these are the strongest proof available.
   If a PDF has several different tables, write one spec per table (each becomes its own data sheet).

**3. Extract (engine 1).** `extract.py <pdf> <spec> <work>/rows.json --engine plumber`
   Must print `OK: every line accounted for`. Unrecognised lines → understand each one and fix the spec (new skip
   regex, subtotal, continuation…). NEVER broaden a regex just to silence a line you have not looked at.

**4. Arithmetic proof.** `checks.py <work>/rows.json <work>/checks.json` → `ALL ARITHMETIC CHECKS PASSED`.
   A failure means a mis-assigned column or misread value: investigate in the PDF, never "fix" numbers.
   If it reports no arithmetic available, note it: the proof then rests on gates 5–8.

**5. Engine 2 + agreement.** `extract.py ... <work>/rows_fitz.json --engine fitz` then
   `compare_rows.py <work>/rows.json <work>/rows_fitz.json` → `differences 0`.

**6. Build.** `build_xlsx.py --out <work>/out/<name>.xlsx --table <work>/rows.json <work>/checks.json [--table ...]`
   Name: `<pdf stem>_<ACCOUNT/ENTITY NAME in caps with underscores>.xlsx` when an account/entity name is known,
   else `<pdf stem>.xlsx`.

**7. Recalculate in Excel + display gate.** PowerShell tool:
   `& "$SK\scripts\excel_finalize.ps1" -Xlsx <work>\out\<name>.xlsx -CsvDir <work>\display -TimeoutSec <60 + rows*cols/80>`
   then `verify_display.py --xlsx <xlsx> --csvdir <work>/display <rows.json ...>` → `DISPLAY VERIFICATION PASSED`
   (every displayed cell == printed string, 0 formula errors, Summary all MATCH).
   No Excel available → LibreOffice recalc (xlsx skill's recalc.py) and tell the user the display gate used
   LibreOffice, which is weaker.

**8. Independent subagents — ALWAYS, all in ONE message so they run in parallel** (prompts in
   `references/verification-agents.md`):
   - 1 × **independent text auditor**: re-extracts every row with pypdfium2 + its own parser (it is NOT given the
     spec or scripts), compares every cell and every printed total with the workbook.
   - N × **visual auditors**: first `visual_pack.py <pdf> <rows.json> <work>/display/<sheet>.csv <work>/visual`,
     then ~12 pages per agent, covering EVERY page; each reads the page images and compares every printed line
     with that page's Excel listing.
   Any discrepancy → verify against the PDF yourself, fix the spec/code, rerun from step 3, and re-verify the
   affected scope with fresh agents. Do not deliver until every agent reports 0 discrepancies.

**9. Deliver.** Copy `<work>/out/<name>.xlsx` next to the source PDF (check it is not open/locked; don't clobber
   files you didn't create without asking). Confirm the copy by SHA-256 against the verified file.

**10. Report** to the user: file path(s); a table per file of rows, display cells compared, engine agreement,
   arithmetic checks (running balance x/x, printed totals x/x), subagent results (pages covered, lines compared,
   discrepancies); the proof level (arithmetic-proven vs engine+visual only); caveats (e.g. derived opening
   balance, text truncated in the PDF itself, wrapped lines joined with a space).

Read `references/lessons.md` before changing any script — it records why each design choice exists.
