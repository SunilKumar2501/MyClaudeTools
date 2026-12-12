"""Cell-by-cell comparison of two rows.json files (e.g. pdfplumber vs PyMuPDF extraction).

  python -I compare_rows.py <a.json> <b.json>
Exit 1 on any difference.
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, json

a, b = (json.load(open(p, encoding="utf-8")) for p in sys.argv[1:3])
diffs = []
if a["columns"] != b["columns"]:
    diffs.append(f"columns differ {a['columns']} vs {b['columns']}")
if len(a["rows"]) != len(b["rows"]):
    diffs.append(f"row count {len(a['rows'])} vs {len(b['rows'])}")
cells = 0
for i, (x, y) in enumerate(zip(a["rows"], b["rows"])):
    if x["page"] != y["page"]:
        diffs.append(f"row {i+1}: page {x['page']} vs {y['page']}")
    for col, u, v in zip(a["columns"], x["cells"], y["cells"]):
        cells += 1
        if u != v:
            diffs.append(f"row {i+1} {col}: {u!r} vs {v!r}")
if [(s["name"], s["after_row"], s["values"]) for s in a["subtotals"]] != \
   [(s["name"], s["after_row"], s["values"]) for s in b["subtotals"]]:
    diffs.append("subtotal lines differ")
for k in ("opening", "meta"):
    if a.get(k) != b.get(k):
        diffs.append(f"{k}: {a.get(k)!r} vs {b.get(k)!r}")
print(f"{a['engine']} vs {b['engine']}: rows {len(a['rows'])}/{len(b['rows'])}, cells compared {cells}, "
      f"subtotal lines {len(a['subtotals'])}/{len(b['subtotals'])}, differences {len(diffs)}")
for d in diffs[:40]:
    print("  ", d)
sys.exit(1 if diffs else 0)
