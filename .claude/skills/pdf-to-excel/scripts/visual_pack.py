"""Prepare material for visual-verification subagents.

  python -I visual_pack.py <pdf> <rows.json> <sheet.csv> <outdir> [--dpi 200] [--strips 3]

Writes <outdir>/p{N}_{k}.png (page N cut into overlapping horizontal strips) and
<outdir>/p{N}_excel.txt: the Excel rows for that page AS EXCEL DISPLAYS THEM
("R<excel row> | cell | cell ..."), plus the subtotal lines printed on that page.
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, os, csv, json, argparse
import fitz

ap = argparse.ArgumentParser()
ap.add_argument("pdf"); ap.add_argument("rows"); ap.add_argument("csv"); ap.add_argument("outdir")
ap.add_argument("--dpi", type=int, default=200); ap.add_argument("--strips", type=int, default=3)
a = ap.parse_args()
os.makedirs(a.outdir, exist_ok=True)
R = json.load(open(a.rows, encoding="utf-8"))
shown = list(csv.reader(open(a.csv, encoding="utf-8-sig", newline="")))
hdr, body = shown[0], shown[1:]
assert len(body) == len(R["rows"]), "CSV and rows.json disagree on row count"
by_page = {}
for i, (row, disp) in enumerate(zip(R["rows"], body)):
    by_page.setdefault(row["page"], []).append(f"R{i+2} | " + " | ".join(c.replace(chr(10), " ⏎ ") for c in disp[:len(R["columns"])]))
subs = {}
for s in R["subtotals"]:
    subs.setdefault(s["page"], []).append(f"{s['name']} (after Excel row {s['after_row']+1}): {s['values']}")
with fitz.open(a.pdf) as d:
    for pno, pg in enumerate(d, 1):
        pix = pg.get_pixmap(dpi=a.dpi)
        img = fitz.Pixmap(pix, 0) if pix.alpha else pix
        h, w = img.height, img.width
        step = h // a.strips; ov = int(step * 0.08)
        for k in range(a.strips):
            y0 = max(0, k * step - ov); y1 = min(h, (k + 1) * step + ov)
            clip = fitz.Rect(0, y0 * 72 / a.dpi, pg.rect.width, y1 * 72 / a.dpi)
            pg.get_pixmap(dpi=a.dpi, clip=clip).save(os.path.join(a.outdir, f"p{pno}_{k}.png"))
        with open(os.path.join(a.outdir, f"p{pno}_excel.txt"), "w", encoding="utf-8") as f:
            f.write("(⏎ = line break inside the Excel cell, i.e. the printed text continues on the next printed line)" + chr(10))
            f.write("COLUMNS: " + " | ".join(hdr[:len(R["columns"])]) + "\n")
            f.write("\n".join(by_page.get(pno, [])) + "\n")
            if subs.get(pno):
                f.write("\nSUBTOTAL LINES EXTRACTED ON THIS PAGE:\n" + "\n".join(subs[pno]) + "\n")
print(f"pages {len(by_page)} with rows; images + listings in {a.outdir}")
