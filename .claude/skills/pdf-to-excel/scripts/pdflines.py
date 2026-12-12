"""Rebuild text lines from a text-based PDF using exact character positions.

Two independent engines are supported so results can be cross-checked:
  plumber -> pdfplumber (pdfminer.six)      fitz -> PyMuPDF (MuPDF)

Grid lines: for monospaced reports every character is mapped to an exact column, so
spacing inside fields is reproduced exactly. Non-grid lines are rebuilt from words.

Usage (always run with `python -I`):
  python -I pdflines.py probe <pdf>
  python -I pdflines.py dump  <pdf> <out.txt> [--engine plumber|fitz] [--grid-size N]
  python -I pdflines.py words <pdf> [--pages 1-2]   # each word with x0-x1 (for words-mode column ranges)
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, json, argparse, collections

ENGINES = ("plumber", "fitz")


def load_chars(pdf, engine):
    """Return list (per page) of char dicts: text, x0, x1, top, bottom, size, font."""
    pages = []
    if engine == "plumber":
        import pdfplumber
        with pdfplumber.open(pdf) as d:
            for pg in d.pages:
                pages.append([dict(text=c["text"], x0=c["x0"], x1=c["x1"], top=c["top"], bottom=c["bottom"],
                                   size=round(c["size"], 1), font=c.get("fontname", "")) for c in pg.chars])
    elif engine == "fitz":
        import fitz
        with fitz.open(pdf) as d:
            for pg in d:
                cs = []
                for b in pg.get_text("rawdict")["blocks"]:
                    for ln in b.get("lines", []):
                        for sp in ln["spans"]:
                            for c in sp["chars"]:
                                x0, y0, x1, y1 = c["bbox"]
                                cs.append(dict(text=c["c"], x0=x0, x1=x1, top=y0, bottom=y1,
                                               size=round(sp["size"], 1), font=sp["font"]))
                pages.append(cs)
    else:
        raise ValueError(engine)
    return pages


def group_lines(chars):
    cs = [c for c in chars if c["text"].strip()]
    cs.sort(key=lambda c: ((c["top"] + c["bottom"]) / 2, c["x0"]))
    lines, cur, cy = [], [], None
    for c in cs:
        y = (c["top"] + c["bottom"]) / 2
        if cur and abs(y - cy) > max(1.0, 0.45 * c["size"]):
            lines.append(cur); cur = []
        if not cur:
            cy = y
        cur.append(c)
    if cur:
        lines.append(cur)
    lines = [sorted(l, key=lambda c: c["x0"]) for l in lines]
    # Explicit space characters: some generators draw word spaces narrower than the gap
    # threshold ("CONSTRUCTION LIMITED" would become one word). Attach each space char to the
    # line it sits in (same y band, strictly inside the line's x span); words_of splits on it.
    spaces = [c for c in chars if c["text"] == " "]
    if spaces and lines:
        bands = [((sum((c["top"] + c["bottom"]) / 2 for c in l) / len(l)), l[0]["x0"], l[-1]["x1"], l) for l in lines]
        for s in spaces:
            sy = (s["top"] + s["bottom"]) / 2
            for y, xa, xb, l in bands:
                if abs(sy - y) <= max(1.0, 0.45 * l[0]["size"]) and xa < (s["x0"] + s["x1"]) / 2 < xb:
                    l.append(s); break
        lines = [sorted(l, key=lambda c: c["x0"]) for l in lines]
    return lines


def fit_grid(all_lines, size=None):
    """Fit x0 = origin + pitch*col for chars of the dominant (or given) font size."""
    sizes = collections.Counter(c["size"] for l in all_lines for c in l)
    if not sizes:
        return None
    dom = size if size is not None else sizes.most_common(1)[0][0]
    cs = [c for l in all_lines for c in l if c["size"] == dom]
    widths = collections.Counter(round(c["x1"] - c["x0"], 2) for c in cs)
    w, cnt = widths.most_common(1)[0]
    if w <= 0:
        return None
    p, o = w, min(c["x0"] for c in cs)
    for _ in range(4):
        cols = [round((c["x0"] - o) / p) for c in cs]
        n = len(cs); sx = sum(cols); sy = sum(c["x0"] for c in cs)
        sxx = sum(k * k for k in cols); sxy = sum(k * c["x0"] for k, c in zip(cols, cs))
        den = n * sxx - sx * sx
        if den == 0:
            break
        p = (n * sxy - sx * sy) / den; o = (sy - p * sx) / n
    resid = [abs((c["x0"] - o) / p - round((c["x0"] - o) / p)) for c in cs]
    return dict(size=dom, pitch=p, origin=o, mono_share=cnt / len(cs),
                on_grid_share=sum(r < 0.1 for r in resid) / len(cs), max_resid=max(resid), chars=len(cs))


def words_of(line):
    """Words as [x0, x1, text, sep]: sep = separator to put BEFORE the word when rebuilding text.
    A run of k explicit space chars gives k spaces (printed double spaces are kept); a word
    split only by a visual gap gets one space."""
    ws, cur, nsp, lead = [], [], 0, 0
    for c in line:
        if c["text"] == " ":  # explicit space char = word boundary, whatever its width
            if cur:
                ws.append((cur, lead)); cur = []
            nsp += 1
            continue
        if cur and (nsp or c["x0"] - cur[-1]["x1"] > 0.25 * c["size"]):
            ws.append((cur, lead)); cur = []
        if not cur:
            lead = nsp
        nsp = 0
        cur.append(c)
    if cur:
        ws.append((cur, lead))
    return [[round(w[0]["x0"], 2), round(w[-1]["x1"], 2), "".join(c["text"] for c in w), " " * max(1, k)]
            for w, k in ws]


def extract_lines(pdf, engine="plumber", grid_size=None, use_grid=True):
    pages = load_chars(pdf, engine)
    per_page = [group_lines(p) for p in pages]
    grid = fit_grid([[c for c in l if c["text"] != " "] for pl in per_page for l in pl], grid_size) if use_grid else None
    ok_grid = bool(grid and grid["mono_share"] > 0.97 and grid["on_grid_share"] > 0.999)
    out = []
    for pno, pl in enumerate(per_page, 1):
        for full in pl:
            l = [c for c in full if c["text"] != " "]  # grid placement uses visible chars only
            rec = dict(page=pno, y=round((l[0]["top"] + l[0]["bottom"]) / 2, 2), size=l[0]["size"],
                       words=words_of(full), grid=False)
            if ok_grid and all(c["size"] == grid["size"] for c in l):
                cols, clash = {}, False
                for c in l:
                    k = (c["x0"] - grid["origin"]) / grid["pitch"]
                    if abs(k - round(k)) > 0.15 or round(k) < 0 or round(k) in cols:
                        clash = True; break
                    cols[round(k)] = c["text"]
                if not clash:
                    rec["grid"] = True
                    rec["text"] = "".join(cols.get(i, " ") for i in range(max(cols) + 1))
            if not rec["grid"]:
                rec["text"] = "".join((w[3] if i else "") + w[2] for i, w in enumerate(rec["words"]))
            out.append(rec)
    return out, grid, [len(p) for p in pages]


def probe(pdf):
    for eng in ENGINES:
        try:
            lines, grid, counts = extract_lines(pdf, eng)
        except Exception as e:  # engine missing or failed
            print(f"[{eng}] FAILED: {e}"); continue
        print(f"===== engine={eng} pages={len(counts)} chars/page min={min(counts)} max={max(counts)}")
        empty = [i + 1 for i, n in enumerate(counts) if n == 0]
        if empty:
            print(f"!!! SCANNED/IMAGE PAGES (no text layer): {empty}  -> this toolkit supports text PDFs only")
        print("grid fit:", json.dumps(grid))
        g = sum(l["grid"] for l in lines)
        print(f"lines={len(lines)} grid_lines={g} non_grid_lines={len(lines) - g}")
        print("font sizes:", collections.Counter(l["size"] for l in lines).most_common(6))
        if eng == "plumber":
            print("--- first 70 lines (page|grid|text) ---")
            for l in lines[:70]:
                print(f"{l['page']:3d}|{'G' if l['grid'] else 'w'}|{l['text']}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=["probe", "dump", "words"])
    ap.add_argument("pdf")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--engine", default="plumber", choices=ENGINES)
    ap.add_argument("--grid-size", type=float, default=None)
    ap.add_argument("--pages", default="1-1")
    a = ap.parse_args()
    if a.cmd == "probe":
        probe(a.pdf)
    elif a.cmd == "words":
        p0, p1 = (int(x) for x in a.pages.split("-"))
        lines, _, _ = extract_lines(a.pdf, a.engine, use_grid=False)
        for l in lines:
            if p0 <= l["page"] <= p1:
                print(f"{l['page']:3d}|" + "  ".join(f"[{w[0]:.1f}-{w[1]:.1f}]{w[2]}" for w in l["words"]))
    else:
        lines, grid, _ = extract_lines(a.pdf, a.engine, a.grid_size)
        with open(a.out, "w", encoding="utf-8") as f:
            for l in lines:
                f.write(f"{l['page']:3d}|{'G' if l['grid'] else 'w'}|{l['text']}\n")
        print(f"wrote {len(lines)} lines -> {a.out}; grid={json.dumps(grid)}")
