# Verification subagent prompts (step 8 — always run, all in one message)

Fill the `<…>` placeholders. Use `subagent_type: general-purpose`, `run_in_background: true`.
Do NOT give agents your spec, scripts or conclusions — independence is the point. Give them the files and the goal.
Relay their findings to the user; never predict results before they arrive.

## A. Independent text auditor (1 agent, all files)

> You are an independent auditor verifying a PDF-to-Excel conversion (financial data; exact to the paisa and to the
> character). Read-only: never modify any PDF or Excel file.
>
> Pairs: <PDF path> -> <verified xlsx path in the work folder> (repeat per file)
>
> The data sheet "<sheet>" mirrors the PDF table: header row 1 = <list the column headers>; one row per printed
> table row, in order. Amount cells are numbers whose number format reproduces the printed text (e.g. "1,01,000.00",
> "12,995.56DR" stored as a negative number). Text cells are text. There are also "Summary" and "Monthly Summary"
> sheets with formulas (cached values saved by Excel).
>
> Build your OWN extraction of every table row with pypdfium2 (PDFium: PdfTextPage count_chars / get_text_range /
> get_charbox) — do not use pdfplumber or PyMuPDF — and your own parser; determine column membership by x-position
> against the header words. Confirm your extraction with any arithmetic the document offers (running balance on
> every row, printed subtotal / brought-forward / grand-total lines).
>
> Verify: (1) headers exactly as printed, nothing extra; (2) row count and order; (3) EVERY cell: text exact
> (including internal spaces and leading zeros), amounts as exact decimals incl. sign/DR/CR, dates; (4) for every
> cell, that Excel's number format applied to the value reproduces the printed string; (5) every printed number in
> the PDF (rows, subtotals, totals, opening balance) is accounted for — count amount-like tokens per page on both
> sides; (6) Summary and Monthly Summary values recomputed from your own extraction.
>
> Safety: run Python with `python -I`, scripts in <scratch>/verify_<run>/text/, paths as arguments.
> Report concisely: method; per file rows compared, cells compared, mismatches per field, token accounting, summary
> checks; exact list of any discrepancy (cell, Excel value, PDF value). Report only what you verified.

## B. Visual auditors (≈12 pages per agent; together they cover EVERY page)

First run `visual_pack.py` so `<work>/visual/` holds `p{N}_{k}.png` strips and `p{N}_excel.txt` listings.

> You are an independent auditor visually verifying, number by number, a PDF-to-Excel conversion (financial data).
> Read-only: never modify the PDF or Excel.
>
> PDF: <pdf>. Excel: <xlsx>. YOUR PAGES: <a>–<b> (inclusive) — check EVERY printed line, no sampling.
> Prepared material in <work>/visual/: for each page N, images p{N}_0.png, p{N}_1.png, p{N}_2.png (overlapping
> horizontal strips, top to bottom) and p{N}_excel.txt (the Excel rows for that page exactly as Excel displays them,
> "R<excel row> | cell | …", plus subtotal lines extracted on that page). You may also render pages yourself
> (PyMuPDF / pypdfium2) and zoom in on anything hard to read.
>
> For every printed table line compare with the listing: every field character by character, every amount digit
> by digit AND the column it is printed under, signs/CR/DR. Confirm the number of lines per page and their order,
> and that no printed line is missing or extra. Check every subtotal / brought-forward / total line printed on your
> pages against the listing's subtotal lines and against sums you compute from the Excel (open it with openpyxl,
> data_only=True).
>
> Safety: `python -I`, own folder <scratch>/verify_<run>/visual_<a>-<b>/.
> Report: table page → lines compared → subtotal lines checked → result; exact list of any discrepancy (page,
> Excel row, field, Excel value vs printed value); any line you could not read confidently.
