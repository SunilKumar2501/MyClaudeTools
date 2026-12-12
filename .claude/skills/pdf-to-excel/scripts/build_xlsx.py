"""Build the Excel workbook from one or more rows.json (+ checks.json) files.

  python -I build_xlsx.py --out <out.xlsx> --table rows.json checks.json [--table rows2.json checks2.json ...]

Sheets: one data sheet per table that MIRRORS the PDF (same headers, same order, nothing added),
"Summary" (source details + reconciliation vs the PDF's printed figures, as live formulas),
"Monthly Summary" when the table has a date column and amount columns (spec "monthly": false to skip).
Every amount cell gets a number format generated from its printed string, so Excel displays it
exactly as the PDF prints it. Text cells are stored as text (leading zeros preserved).
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, os, json, argparse, datetime as dt
from decimal import Decimal
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cellfmt import parse_amount, parse_date, date_excel_format, is_indian, summary_format
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter as CL

F = "Arial"
HF = Font(name=F, bold=True, color="FFFFFF"); HFILL = PatternFill("solid", fgColor="1F4E78")
BASE = Font(name=F, size=10); BOLD = Font(name=F, size=10, bold=True); BLUE = Font(name=F, size=10, color="0000FF")
NOTE = Font(name=F, size=9, italic=True)


def q(sheet):
    return "'" + sheet.replace("'", "''") + "'"


def decimals(vals):
    d = 0
    for v in vals:
        if v and "." in v:
            d = max(d, len(v.split(".")[1].rstrip("CRDrcrd )-").strip()))
    return d or 2


def header(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row=row, column=j, value=h)
        c.font = HF; c.fill = HFILL; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_text(cell, v):
    cell.value = v
    cell.data_type = "s"  # never let '=...' become a formula
    cell.number_format = "@"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    ap.add_argument("--table", nargs=2, action="append", required=True, metavar=("ROWS_JSON", "CHECKS_JSON"))
    a = ap.parse_args()
    wb = Workbook()
    sm = wb.active; sm.title = "Summary"
    tables = [(json.load(open(r, encoding="utf-8")), json.load(open(c, encoding="utf-8"))) for r, c in a.table]
    R0 = tables[0][0]
    sm["A1"] = "PDF to Excel conversion"; sm["A1"].font = Font(name=F, size=13, bold=True)
    multi = len(tables) > 1
    if multi:
        info = [("Source PDFs", f"{len(tables)} files, one data sheet each (details per table below)"),
                ("PDF pages", str(sum(R["page_count"] for R, _ in tables)))]
    else:
        info = [("Source PDF", (R0["spec"].get("source_name") or os.path.basename(R0["source"]))), ("PDF pages", str(R0["page_count"]))]
    info += [("Converted on", dt.date.today().strftime("%d-%m-%Y")),
             ("Extraction", "PDF text layer (no OCR); pdfplumber and PyMuPDF extractions cross-checked")]
    # meta identical in every table goes on top; the rest is listed per table
    common = {k: v for k, v in R0.get("meta", {}).items() if all(R.get("meta", {}).get(k) == v for R, _ in tables)}
    info += list(common.items())
    signed_tabs = []  # (sheet, col letters, OPEN cell, sg, rows, spec, cols, closing) -> consolidated monthly
    r = 2
    for k, v in info:
        sm.cell(r, 1, k).font = BOLD
        write_text(sm.cell(r, 2), str(v)); sm.cell(r, 2).font = BASE
        r += 1
    r += 1
    used = set()
    for R, CK in tables:
        spec, cols, rows = R["spec"], R["columns"], R["rows"]
        dr = spec.get("dr_negative", True)
        name = spec.get("sheet", "Data")[:31]
        while name in used or name in ("Summary", "Monthly Summary"):
            name = (name[:28] + "_" + str(len(used)))
        used.add(name)
        ws = wb.create_sheet(name)
        types = [c.get("type", "text") for c in spec["columns"]]
        header(ws, 1, cols)
        n = len(rows); L = n + 1
        widths = [len(c) for c in cols]
        for i, rw in enumerate(rows, 2):
            for j, (v, ty) in enumerate(zip(rw["cells"], types), 1):
                cell = ws.cell(i, j); cell.font = BASE
                widths[j - 1] = max(widths[j - 1], max(len(x) for x in v.split("\n")))
                cell.alignment = Alignment(vertical="top", wrap_text="\n" in v)
                if v == "" or ty == "blank":
                    continue
                if ty == "amount":
                    val, fmt = parse_amount(v, dr)
                    cell.value = float(val); cell.number_format = fmt
                elif ty == "date":
                    cell.value = parse_date(v, spec["columns"][j - 1]["format"])
                    cell.number_format = date_excel_format(spec["columns"][j - 1]["format"])
                else:
                    write_text(cell, v)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[CL(j)].width = min(max(w + 3, 9), 60)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{CL(len(cols))}{L}"

        # ---------- Summary block ----------
        col_letter = {c: CL(i + 1) for i, c in enumerate(cols)}
        amount_cols = [c for c, t in zip(cols, types) if t == "amount"]
        indian = any(is_indian(rw["cells"][cols.index(c)]) for rw in rows for c in amount_cols)
        rb = spec.get("running_balance")
        sm.cell(r, 1, f"Table: sheet '{name}'").font = Font(name=F, size=12, bold=True); r += 1
        sg = rb.get("signed") if rb else None
        if multi:
            extra = [("Source PDF", (R["spec"].get("source_name") or os.path.basename(R["source"]))), ("PDF pages", str(R["page_count"]))]
            extra += [(k, v) for k, v in R.get("meta", {}).items() if k not in common]
            for k, v in extra:
                sm.cell(r, 1, k).font = BOLD
                write_text(sm.cell(r, 2), str(v)); sm.cell(r, 2).font = BASE
                r += 1
        header(sm, r, ["Item", "Per Excel (formula)", "Per PDF (printed)", "Difference", "Status", "Source / note"]); r += 1
        first = r
        OPEN = None
        rng = lambda c: f"{q(name)}!${col_letter[c]}$2:${col_letter[c]}${L}"
        amt = lambda s: parse_amount(s, dr)[0] if s else Decimal(0)
        grand = None
        for s in R["subtotals"]:
            ss = next(x for x in spec.get("subtotals", []) if x["name"] == s["name"])
            if ss.get("grand_total"):
                grand = (s, ss)

        def line(label, formula, printed=None, note="", expected=None, fmt=None, d=2):
            nonlocal r
            sm.cell(r, 1, label).font = BASE
            sm.cell(r, 2, formula).font = BASE
            if printed is not None:
                sm.cell(r, 3, printed).font = BLUE
                sm.cell(r, 4, f"=ROUND(B{r}-C{r},{d})").font = BASE
                sm.cell(r, 5, f'=IF(D{r}=0,"MATCH","DIFFERENCE")').font = BOLD
            sm.cell(r, 6, note).font = NOTE
            f_ = fmt or summary_format(expected, indian, d)
            for cc in (2, 3, 4):
                sm.cell(r, cc).number_format = f_
            r += 1
            return r - 1

        line("Number of rows", f"=ROWS({rng(cols[0])})", None, f"{n} data rows extracted", fmt="0")
        if sg:
            A, T, B = col_letter[sg["amount"]], col_letter[sg["type"]], col_letter[rb["balance"]]
            newest_first = rb.get("order") == "newest_first"
            ai = cols.index(sg["amount"]); ti = cols.index(sg["type"]); bi = cols.index(rb["balance"])
            sgn = lambda c: (1 if c[ti].strip() in sg["plus"] else -1 if c[ti].strip() in sg["minus"] else 0)
            oldest = rows[-1] if newest_first else rows[0]
            newest = rows[0] if newest_first else rows[-1]
            orow, nrow = (L, 2) if newest_first else (2, L)
            ov = amt(oldest["cells"][bi]) - sgn(oldest["cells"]) * amt(oldest["cells"][ai])
            closev = amt(newest["cells"][bi])
            OPEN = f"$B${r}"
            sm.cell(r, 1, f"Opening balance (DERIVED from the oldest row, Excel row {orow} - not printed in the PDF)").font = BASE
            sm.cell(r, 2, float(ov)).font = BLUE
            sm.cell(r, 2).number_format = summary_format(ov, indian)
            sm.cell(r, 6, "Oldest row balance -/+ its amount; proven only by the continuity check below (if any)").font = NOTE
            r += 1
            if signed_tabs:
                pn, pclose = signed_tabs[-1][0], signed_tabs[-1][7]
                line(f"Opening balance = closing balance of sheet '{pn}' (continuity)", f"={OPEN}", float(pclose),
                     f"Balance printed on the newest row of sheet '{pn}'", expected=ov)
            sums = {}
            for lab, vals in (("Total " + "/".join(sg["minus"]) + " (debits)", sg["minus"]),
                              ("Total " + "/".join(sg["plus"]) + " (credits)", sg["plus"])):
                f_ = "+".join(f'SUMIFS({rng(sg["amount"])},{rng(sg["type"])},"{v}")' for v in vals)
                tot_ = sum(amt(rw["cells"][ai]) for rw in rows if rw["cells"][ti].strip() in vals)
                sums[vals[0]] = line(lab, f"=ROUND({f_},2)", None,
                                     f"Sum of {sg['amount']} where {sg['type']} = {'/'.join(vals)}", expected=tot_)
            line(f"Rows whose {sg['type']} is not {'/'.join(sg['plus'] + sg['minus'])}",
                 f"=ROWS({rng(sg['type'])})" + "".join(f'-COUNTIF({rng(sg["type"])},"{v}")' for v in sg["plus"] + sg["minus"]),
                 0, "Must be 0", fmt="0")
            line("Closing balance = opening + credits - debits",
                 f"=ROUND({OPEN}+B{sums[sg['plus'][0]]}-B{sums[sg['minus'][0]]},2)",
                 float(closev), f"Balance printed on the newest row (Excel row {nrow})", expected=closev)
            line("Closing balance per newest row", f"={q(name)}!{B}{nrow}", float(closev),
                 f"Balance printed on Excel row {nrow}", expected=closev)
            S = lambda c, a_, b_: f"{q(name)}!{c}{a_}:{c}{b_}"
            sexp = lambda a_, b_: ("(" + "+".join(f'({S(T, a_, b_)}="{v}")' for v in sg["plus"]) +
                                   "".join(f'-({S(T, a_, b_)}="{v}")' for v in sg["minus"]) + ")")
            if newest_first:
                inner = f"ROUND({S(B, 2, L - 1)}-{S(B, 3, L)}-{sexp(2, L - 1)}*{S(A, 2, L - 1)},2)<>0"
            else:
                inner = f"ROUND({S(B, 3, L)}-{S(B, 2, L - 1)}-{sexp(3, L)}*{S(A, 3, L)},2)<>0"
            edge = f"ROUND({q(name)}!{B}{orow}-{OPEN}-{sexp(orow, orow)}*{q(name)}!{A}{orow},2)<>0"
            f_ = (f"=SUMPRODUCT(--({inner}))+IF(SUMPRODUCT(--({edge})),1,0)" if n > 1
                  else f"=IF(SUMPRODUCT(--({edge})),1,0)")
            line(f"Rows where balance <> previous balance +/- amount (by {sg['type']})", f_, 0,
                 "Running-balance check on every row; must be 0", fmt="0")
            signed_tabs.append((name, dict(A=A, T=T, B=B), OPEN, sg, rows, spec, cols, closev))
        else:
            if R.get("opening"):
                ov = amt(R["opening"])
                OPEN = f"$B${r}"
                sm.cell(r, 1, "Opening balance (signed; CR/+ positive, DR/- negative)").font = BASE
                sm.cell(r, 2, float(ov)).font = BLUE
                sm.cell(r, 2).number_format = summary_format(ov, indian)
                sm.cell(r, 6, f'Hardcoded from PDF: printed "{R["opening"]}"').font = NOTE
                r += 1
            elif rb and rows:
                c0 = rows[0]["cells"]
                ov = amt(c0[cols.index(rb["balance"])]) - sum(amt(c0[cols.index(c)]) for c in rb.get("plus", [])) + \
                    sum(amt(c0[cols.index(c)]) for c in rb.get("minus", []))
                OPEN = f"$B${r}"
                sm.cell(r, 1, "Opening balance (DERIVED from row 1 - not printed in the PDF)").font = BASE
                sm.cell(r, 2, float(ov)).font = BLUE
                sm.cell(r, 2).number_format = summary_format(ov, indian)
                sm.cell(r, 6, "Row 1 balance - row 1 credits + row 1 debits; row 1 itself is therefore unproven").font = NOTE
                r += 1
            for c in amount_cols:
                if rb and c == rb["balance"]:
                    continue
                d = decimals([rw["cells"][cols.index(c)] for rw in rows])
                total = sum(amt(rw["cells"][cols.index(c)]) for rw in rows)
                formula, printed, note, label = f"=ROUND(SUM({rng(c)}),{d})", None, "", f"Total {c}"
                if grand:
                    s, ss = grand
                    for grp, tgt in ss.get("map", {}).items():
                        if tgt == c:
                            printed = float(amt(s["values"].get(grp, "")))
                            note = f"PDF page {s['page']}, printed '{s['name']}' line"
                            io = ss.get("include_opening")
                            if io and OPEN and R.get("opening") and (io.get("if_positive") == c or io.get("if_negative") == c):
                                part = f"IF({OPEN}>0,{OPEN},0)" if io.get("if_positive") == c else f"IF({OPEN}<0,-{OPEN},0)"
                                formula = f"=ROUND(SUM({rng(c)})+{part},{d})"
                                label += " (incl. opening balance, as printed)"
                                ov = amt(R["opening"])
                                total += ov if (io.get("if_positive") == c and ov > 0) else (-ov if (io.get("if_negative") == c and ov < 0) else 0)
                line(label, formula, printed, note, expected=total, d=d)
            if rb:
                bcol = rb["balance"]
                last = f"{q(name)}!{col_letter[bcol]}{L}"
                lastv = amt(rows[-1]["cells"][cols.index(bcol)])
                printed_close, note = float(lastv), "Balance printed on the last data row"
                if grand:
                    s, ss = grand
                    for grp, tgt in ss.get("map", {}).items():
                        if tgt == "__balance__":
                            printed_close = float(amt(s["values"].get(grp, ""))); note = f"PDF page {s['page']}, printed '{s['name']}' line"
                if OPEN:
                    plus = "".join(f"+SUM({rng(c)})" for c in rb.get("plus", []))
                    minus = "".join(f"-SUM({rng(c)})" for c in rb.get("minus", []))
                    line("Closing balance = opening + credits - debits", f"=ROUND({OPEN}{plus}{minus},2)", printed_close, note, expected=lastv)
                line("Closing balance per last row", f"={last}", printed_close, note, expected=lastv)
                if OPEN:
                    B = lambda c, a_, b_: f"{q(name)}!{col_letter[c]}{a_}:{col_letter[c]}{b_}"
                    inner = f"ROUND({B(bcol,3,L)}-{B(bcol,2,L-1)}" + "".join(f"-{B(c,3,L)}" for c in rb.get("plus", [])) + \
                            "".join(f"+{B(c,3,L)}" for c in rb.get("minus", [])) + ",2)<>0"
                    first_row = f"ROUND({q(name)}!{col_letter[bcol]}2-{OPEN}" + "".join(f"-N({q(name)}!{col_letter[c]}2)" for c in rb.get("plus", [])) + \
                                "".join(f"+N({q(name)}!{col_letter[c]}2)" for c in rb.get("minus", [])) + ",2)<>0"
                    f_ = f"=SUMPRODUCT(--({inner}))+IF({first_row},1,0)" if n > 1 else f"=IF({first_row},1,0)"
                    line("Rows where balance <> previous balance + credits - debits", f_, 0, "Running-balance check on every row; must be 0", fmt="0")
        last_row = r - 1
        green = PatternFill("solid", fgColor="C6EFCE"); red = PatternFill("solid", fgColor="FFC7CE")
        sm.conditional_formatting.add(f"E{first}:E{last_row}", CellIsRule(operator="equal", formula=['"MATCH"'], font=Font(name=F, bold=True, color="006100"), fill=green))
        sm.conditional_formatting.add(f"E{first}:E{last_row}", CellIsRule(operator="equal", formula=['"DIFFERENCE"'], font=Font(name=F, bold=True, color="9C0006"), fill=red))
        sm.cell(r, 1, "Toolkit checks (Python, exact decimal arithmetic on the extracted PDF values):").font = BOLD; r += 1
        for ck in CK.get("checks", []):
            sm.cell(r, 1, "- " + ck).font = BASE; r += 1
        r += 1

        # ---------- Monthly ----------
        dcols = [c for c, t in zip(cols, types) if t == "date"]
        mcols = [c for c in amount_cols if not (rb and c == rb["balance"])]
        if spec.get("monthly", True) and dcols and mcols and not sg:
            dc = dcols[0]
            mname = "Monthly Summary" if len(tables) == 1 else ("Monthly " + name)[:31]
            m = wb.create_sheet(mname)
            heads = ["Month", "Month start", "Month end", "No. of rows"] + [f"Total {c}" for c in mcols]
            has_close = bool(rb and OPEN)
            if has_close:
                heads += ["Net (credits - debits)", "Closing balance (signed)"]
            header(m, 1, heads)
            dates = [parse_date(rw["cells"][cols.index(dc)], spec["columns"][cols.index(dc)]["format"]) for rw in rows if rw["cells"][cols.index(dc)]]
            months = sorted({(d.year, d.month) for d in dates})
            drng = rng(dc)
            for i, (y, mo) in enumerate(months, 2):
                st = dt.datetime(y, mo, 1); en = dt.datetime(y + (mo == 12), mo % 12 + 1, 1) - dt.timedelta(days=1)
                vals = [st.strftime("%b-%Y"), st, en, f'=COUNTIFS({drng},">="&B{i},{drng},"<="&C{i})']
                vals += [f'=ROUND(SUMIFS({rng(c)},{drng},">="&B{i},{drng},"<="&C{i}),2)' for c in mcols]
                if has_close:
                    k = 5 + len(mcols)
                    net = "+".join(f"{CL(5 + mcols.index(c))}{i}" for c in rb.get("plus", []) if c in mcols) or "0"
                    neg = "".join(f"-{CL(5 + mcols.index(c))}{i}" for c in rb.get("minus", []) if c in mcols)
                    vals += [f"=ROUND({net}{neg},2)", f"=ROUND(Summary!{OPEN}+SUM(${CL(k)}$2:{CL(k)}{i}),2)"]
                m.append(vals)
                for c in m[i]: c.font = BASE
                m[f"B{i}"].number_format = m[f"C{i}"].number_format = "dd-mm-yyyy"
                for j in range(5, len(heads) + 1):
                    # column totals are non-negative -> lakh/crore format if the PDF uses it; net/closing are signed
                    m.cell(i, j).number_format = summary_format(None, indian) if j < 5 + len(mcols) else SIGNED
            k = len(months) + 2
            m.cell(k, 1, "Total").font = BOLD
            m.cell(k, 4, f"=SUM(D2:D{k-1})").font = BOLD
            for j in range(5, 5 + len(mcols) + (1 if has_close else 0)):
                m.cell(k, j, f"=ROUND(SUM({CL(j)}2:{CL(j)}{k-1}),2)").font = BOLD
                m.cell(k, j).number_format = m.cell(2, j).number_format
            for j in range(1, len(heads) + 1):
                m.column_dimensions[CL(j)].width = 14 if j > 1 else 11
            m.freeze_panes = "A2"
            m.cell(k + 2, 1, f"Rows grouped by the '{dc}' column; formulas reference sheet '{name}'.").font = NOTE

    if signed_tabs and all(t[5].get("monthly", True) for t in signed_tabs):
        consolidated_monthly(wb, signed_tabs)
    sm.column_dimensions["A"].width = 58
    for col, w in zip("BCDEF", [20, 20, 12, 13, 50]):
        sm.column_dimensions[col].width = w
    wb.save(a.out)
    print("saved", a.out)


SIGNED = "#,##0.00;-#,##0.00;0.00"  # signed monthly figures (net / closing): unambiguous for any magnitude


def consolidated_monthly(wb, tabs):
    """One Monthly Summary across every signed-amount sheet (single Amount column + DR/CR Type column)."""
    m = wb.create_sheet("Monthly Summary")
    sg0 = tabs[0][3]
    heads = ["Month", "Month start", "Month end", "No. of rows", "Total " + "/".join(sg0["minus"]) + " (debits)",
             "Total " + "/".join(sg0["plus"]) + " (credits)", "Net (credits - debits)", "Closing balance"]
    header(m, 1, heads)
    months, first = set(), None
    for name, Lt, OPEN, sg, rows, spec, cols, _ in tabs:
        dc = next(c for c in spec["columns"] if c.get("type") == "date")
        di = cols.index(dc["name"])
        ds = [parse_date(rw["cells"][di], dc["format"]) for rw in rows if rw["cells"][di]]
        months |= {(d.year, d.month) for d in ds}
        if ds and (first is None or min(ds) < first[0]):
            first = (min(ds), OPEN, name)
        Lt["D"] = CL(di + 1)
    months = sorted(months)
    for i, (y, mo) in enumerate(months, 2):
        st = dt.datetime(y, mo, 1); en = dt.datetime(y + (mo == 12), mo % 12 + 1, 1) - dt.timedelta(days=1)
        cnt, dr_, cr_ = [], [], []
        for name, Lt, OPEN, sg, rows, spec, cols, _ in tabs:
            L = len(rows) + 1
            R_ = lambda c: f"{q(name)}!${c}$2:${c}${L}"
            win = f'{R_(Lt["D"])},">="&$B{i},{R_(Lt["D"])},"<="&$C{i}'
            cnt.append(f"COUNTIFS({win})")
            dr_ += [f'SUMIFS({R_(Lt["A"])},{R_(Lt["T"])},"{v}",{win})' for v in sg["minus"]]
            cr_ += [f'SUMIFS({R_(Lt["A"])},{R_(Lt["T"])},"{v}",{win})' for v in sg["plus"]]
        vals = [st.strftime("%b-%Y"), st, en, "=" + "+".join(cnt), f"=ROUND({'+'.join(dr_)},2)",
                f"=ROUND({'+'.join(cr_)},2)", f"=ROUND(F{i}-E{i},2)", f"=ROUND(Summary!{first[1]}+SUM($G$2:G{i}),2)"]
        m.append(vals)
        for c in m[i]: c.font = BASE
        m[f"B{i}"].number_format = m[f"C{i}"].number_format = "dd-mm-yyyy"
        for j in range(5, 9):
            m.cell(i, j).number_format = SIGNED
    k = len(months) + 2
    m.cell(k, 1, "Total").font = BOLD
    m.cell(k, 4, f"=SUM(D2:D{k-1})").font = BOLD
    for j in (5, 6, 7):
        m.cell(k, j, f"=ROUND(SUM({CL(j)}2:{CL(j)}{k-1}),2)").font = BOLD
        m.cell(k, j).number_format = SIGNED
    for j in range(1, len(heads) + 1):
        m.column_dimensions[CL(j)].width = 16 if j > 1 else 11
    m.freeze_panes = "A2"
    m.cell(k + 2, 1, f"Rows grouped by date across sheets {', '.join(t[0] for t in tabs)}; closing balance starts from "
                     f"the opening balance of sheet '{first[2]}' (Summary {first[1]}).").font = NOTE

if __name__ == "__main__":
    main()
