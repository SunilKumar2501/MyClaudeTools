# Layout spec format (`spec.json`)

One spec describes ONE table layout. Keys starting with `_` are comments.

| key | meaning |
|---|---|
| `sheet` | Data-sheet name in Excel (≤31 chars). |
| `mode` | `"grid"` (monospaced; columns are character positions) or `"words"` (columns are x ranges in points). |
| `grid_size` | Optional: font size of the body text if the dominant size is not the table body. |
| `row_start` | Regex (searched in the rebuilt line text) that identifies a data row. |
| `row_length` | Grid only, optional: every data row must be exactly this many characters (catches layout drift). |
| `columns` | Ordered list; see below. |
| `dr_negative` | Default `true`: amounts with suffix DR/Dr/D/DB are stored negative (they still display "…DR"). |
| `exactly_one` | List of column groups where every row must have exactly one non-empty value, e.g. `[["Debit","Credit"]]`. |
| `running_balance` | `{"balance": col, "plus": [cols], "minus": [cols]}` — prev balance + plus − minus = printed balance on every row. Single amount column + type column: `{"balance": col, "signed": {"amount": col, "type": col, "plus": ["CR"], "minus": ["DR"]}}`. Add `"order": "newest_first"` when rows are printed newest first (opening is then derived from the LAST row). |
| `opening` | `{"regex": "...(?P<amount>...)"}` — printed opening balance line. If absent, opening is derived from row 1 (row 1 then unproven). |
| `subtotals` | Printed totals lines; see below. |
| `meta` | `{"Label": "regex with ONE capture group"}` — first match per label goes to the Summary sheet; matching lines are consumed. |
| `skip` | Regex list for lines to ignore (page headers/footers, column header lines, rules). Make them specific (anchor with `^…$`). |
| `continuation` | `"error"` (default) or `"append"`: an unmatched line with text only in TEXT columns is appended to the previous row. |
| `continuation_join` | String used when appending (default one space). Per column `"join"` overrides it (`"
"` keeps the printed line break in the cell; `""` for character-wrapped values). |
| `source_name` | Original PDF file name shown on the Summary sheet (the work copy is called src.pdf). |
| `monthly` | `false` to suppress the Monthly Summary sheet. |
| `pages` | Optional `[first, last]` PDF page range. |

## Columns
Grid: `{"name","start","end","type", ...}` — `[start, end)` character columns of the rebuilt line. Ranges must cover
every non-space character of a data row (any character outside all ranges fails the row — catches bleed between
columns). Take positions from the header line and from right-aligned amounts in `pdflines.py dump`.

Words: `{"name","x_start","x_end","type", ...}` — a word belongs to the column containing its centre x. Ranges
should tile the table width. Get x positions from `pdflines.py words`.

Column flag `"wrap": true`: a continuation line may carry text in this (non-text) column, e.g. an amount the
generator broke over two lines ("2,193,048.0" / "0" → join `""`). The row above must already have a value there.

Types: `text` (stored as text, leading zeros kept), `amount` (value + per-cell display format generated from the
printed string), `date` (needs `"format"`, a Python strptime format such as `"%d-%m-%Y"`; Excel display format is
derived from it; use `%-d` / `%-m` for a day/month printed without a leading zero, e.g. "1 Nov 2026" = `"%-d %b %Y"` -> Excel `d mmm yyyy`), `blank` (must always be empty). `"required": true` → cell may never be empty.
If a date's printed form cannot be reproduced by an Excel date format (e.g. upper-case month names), use `text`.

## Subtotals
```json
{"name": "Brought Forward", "regex": "^ {9}Brought Forward :.{31}(?P<dr>.{20})(?P<cr>.{22})(?P<bal>.{24})$",
 "kind": "cumulative", "map": {"dr": "Debit Amt.", "cr": "Credit Amt.", "bal": "__balance__"},
 "include_opening": {"if_positive": "Credit Amt.", "if_negative": "Debit Amt."}, "grand_total": false}
```
- Named groups capture the printed numbers (blank → 0). In grid mode, fixed-width groups (`.{20}`) keep blank fields
  in the right column; in words mode use `\S+` groups.
- `map`: group → column it totals, or `__balance__` (must equal the running balance at that point).
- `kind`: `cumulative` = all rows so far; `since_last` = rows since the previous line of the same name (page totals).
- `include_opening`: the printed totals include the opening balance in that column (common in Indian bank registers).
- `grand_total: true` marks the final total line; its figures appear on the Summary sheet as "Per PDF (printed)".
