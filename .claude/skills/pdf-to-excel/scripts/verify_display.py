"""Final gate: what Excel DISPLAYS must equal what the PDF PRINTS, cell for cell.

  python -I verify_display.py --xlsx <out.xlsx> --csvdir <dir from excel_finalize.ps1> rows.json [rows2.json ...]

Checks: data-sheet headers == PDF column names; row count; every cell's displayed text == printed
string; no formula errors anywhere in the workbook; no "DIFFERENCE" on the Summary sheet.
Exit 1 on any failure.
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, os, csv, json, argparse
from openpyxl import load_workbook

ap = argparse.ArgumentParser()
ap.add_argument("--xlsx", required=True); ap.add_argument("--csvdir", required=True)
ap.add_argument("rows", nargs="+")
a = ap.parse_args()
fails = []
wb = load_workbook(a.xlsx, data_only=True)
used = set()
for rp in a.rows:
    R = json.load(open(rp, encoding="utf-8"))
    name = R["spec"].get("sheet", "Data")[:31]
    while name in used or name in ("Summary", "Monthly Summary"):
        name = name[:28] + "_" + str(len(used))
    used.add(name)
    data = list(csv.reader(open(os.path.join(a.csvdir, name + ".csv"), encoding="utf-8-sig", newline="")))
    hdr, body = data[0], data[1:]
    ncol = len(R["columns"])
    if hdr[:ncol] != R["columns"] or any(h for h in hdr[ncol:]):
        fails.append(f"[{name}] header {hdr} != {R['columns']}")
    if len(body) != len(R["rows"]):
        fails.append(f"[{name}] rows displayed {len(body)} != extracted {len(R['rows'])}")
    mism = 0
    for i, (shown, row) in enumerate(zip(body, R["rows"])):
        shown = shown + [""] * (ncol - len(shown))
        if any(x for x in shown[ncol:]):
            fails.append(f"[{name}] row {i+2}: values beyond the PDF columns {shown[ncol:]}")
        for col, s, p in zip(R["columns"], shown, row["cells"]):
            if s != p:
                mism += 1
                if mism <= 25:
                    fails.append(f"[{name}] Excel row {i+2} col '{col}': displayed {s!r} vs printed {p!r}")
    print(f"[{name}] rows {len(body)}, cells compared {len(body) * ncol}, display mismatches {mism}")
errs = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row
        if isinstance(c.value, str) and c.value in ("#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")]
if errs:
    fails.append(f"formula errors: {errs[:10]}")
diff = [c.coordinate for row in wb["Summary"].iter_rows() for c in row if c.value == "DIFFERENCE"]
matches = sum(1 for row in wb["Summary"].iter_rows() for c in row if c.value == "MATCH")
if diff:
    fails.append(f"Summary shows DIFFERENCE at {diff}")
print(f"formula errors: {len(errs)}; Summary MATCH: {matches}, DIFFERENCE: {len(diff)}")
if fails:
    print("FAILED:"); [print("  ", f) for f in fails]; sys.exit(1)
print("DISPLAY VERIFICATION PASSED")
