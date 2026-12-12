"""Apply a layout spec to a PDF and write rows.json (raw printed strings = source of truth).

  python -I extract.py <pdf> <spec.json> <rows.json> [--engine plumber|fitz]

Strict by design: every line must be a data row, a subtotal/opening/meta line, or match a
skip regex. Anything else is reported and the run FAILS (exit 2). Never loosen the spec to
hide a line you do not understand.
See SKILL.md / references/spec-format.md for the spec format.
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, os, re, json, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pdflines import extract_lines
from cellfmt import parse_amount, parse_date


def slice_grid(text, cols):
    covered = set()
    cells = []
    for c in cols:
        cells.append(text[c["start"]:c["end"]])
        covered.update(range(c["start"], c["end"]))
    stray = [(i, ch) for i, ch in enumerate(text) if ch != " " and i not in covered]
    return cells, stray


def slice_words(words, cols):
    buckets = [[] for _ in cols]
    stray = []
    for w in words:
        x0, x1, t = w[:3]
        sep = w[3] if len(w) > 3 else " "  # printed run of spaces before this word (>= 1)
        cx = (x0 + x1) / 2
        for k, c in enumerate(cols):
            if c["x_start"] <= cx < c["x_end"]:
                buckets[k].append((sep, t)); break
        else:
            stray.append((cx, t))
    return ["".join((sp if i else "") + t for i, (sp, t) in enumerate(b)) for b in buckets], stray


def clean(cell, ctype):
    return cell.strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf"); ap.add_argument("spec"); ap.add_argument("out")
    ap.add_argument("--engine", default="plumber", choices=["plumber", "fitz"])
    a = ap.parse_args()
    spec = json.load(open(a.spec, encoding="utf-8"))
    mode = spec.get("mode", "grid")
    cols = spec["columns"]
    dr_neg = spec.get("dr_negative", True)
    lines, grid, counts = extract_lines(a.pdf, a.engine, spec.get("grid_size"), use_grid=(mode == "grid"))
    if any(n == 0 for n in counts):
        sys.exit(f"SCANNED/IMAGE PAGES FOUND (no text layer): {[i+1 for i,n in enumerate(counts) if n==0]} - text PDFs only")
    pages = spec.get("pages")
    row_re = re.compile(spec["row_start"])
    skip = [re.compile(r) for r in spec.get("skip", [])]
    meta_re = {k: re.compile(v) for k, v in spec.get("meta", {}).items()}
    open_re = re.compile(spec["opening"]["regex"]) if spec.get("opening") else None
    subs = [(s, re.compile(s["regex"])) for s in spec.get("subtotals", [])]
    cont = spec.get("continuation", "error")
    joiner = spec.get("continuation_join", " ")

    rows, subtotals, meta, opening, problems = [], [], {}, None, []
    for ln in lines:
        if pages and not (pages[0] <= ln["page"] <= pages[1]):
            continue
        t = ln["text"]
        where = f"p{ln['page']} y{ln['y']}"
        hit = False
        for s, rx in subs:
            m = rx.search(t)
            if m:
                subtotals.append(dict(name=s["name"], page=ln["page"], after_row=len(rows),
                                      values={k: (v or "").strip() for k, v in m.groupdict().items()}, line=t))
                hit = True; break
        if hit:
            continue
        if open_re and (m := open_re.search(t)):
            if opening is not None:
                problems.append(f"{where}: second opening-balance line: {t!r}")
            opening = m.group("amount").strip(); continue
        mk = [k for k, rx in meta_re.items() if rx.search(t)]
        if mk:
            for k in mk:
                meta.setdefault(k, meta_re[k].search(t).group(1).strip())
            continue
        if any(rx.search(t) for rx in skip):
            continue
        is_row = bool(row_re.search(t))
        if mode == "grid":
            if not ln["grid"]:
                problems.append(f"{where}: line is not on the character grid: {t!r}"); continue
            if is_row and spec.get("row_length") and len(t) != spec["row_length"]:
                problems.append(f"{where}: row length {len(t)} != {spec['row_length']}: {t!r}"); continue
            cells, stray = slice_grid(t, cols)
        else:
            cells, stray = slice_words(ln["words"], cols)
        if stray:
            problems.append(f"{where}: text outside every column {stray}: {t!r}"); continue
        cells = [clean(c, col.get("type", "text")) for c, col in zip(cells, cols)]
        if is_row:
            rows.append(dict(page=ln["page"], cells=cells, line=t))
            continue
        # continuation: only TEXT columns, or columns explicitly marked "wrap": true (the generator
        # breaks long values over two lines, e.g. an amount "2,193,048.0" + "0"), may hold text.
        # Per-column "join" overrides continuation_join ("" for character-wrapped numbers,
        # "\n" to keep the printed line break inside the cell).
        if cont == "append" and rows and any(cells) and all(c == "" for c, col in zip(cells, cols)
                                                            if col.get("type", "text") != "text" and not col.get("wrap")):
            prev = rows[-1]["cells"]
            for k, (c, col) in enumerate(zip(cells, cols)):
                if c:
                    if col.get("wrap") and not prev[k]:
                        problems.append(f"{where}: wrapped '{col['name']}' text {c!r} but the row above has no value there"); continue
                    j = col.get("join", joiner)
                    prev[k] = (prev[k] + j + c) if prev[k] else c
            rows[-1]["line"] += "\n" + t
            continue
        problems.append(f"{where}: UNRECOGNISED line: {t!r}")

    # type validation
    for i, r in enumerate(rows):
        for c, col in zip(r["cells"], cols):
            ty = col.get("type", "text")
            try:
                if c == "":
                    if col.get("required"):
                        raise ValueError("required cell is empty")
                elif ty == "amount":
                    parse_amount(c, dr_neg)
                elif ty == "date":
                    parse_date(c, col["format"])
                elif ty == "blank":
                    raise ValueError("expected empty column has a value")
            except ValueError as e:
                problems.append(f"row {i+1} (p{r['page']}) column {col['name']!r} value {c!r}: {e}")
    for s in subtotals:
        for k, v in s["values"].items():
            if v:
                try: parse_amount(v, dr_neg)
                except ValueError as e: problems.append(f"subtotal {s['name']} p{s['page']} {k}={v!r}: {e}")
    if spec.get("opening") and opening is None:
        problems.append("opening balance regex given but no opening line found")

    out = dict(source=os.path.abspath(a.pdf), engine=a.engine, mode=mode, grid=grid, page_count=len(counts),
               spec=spec, meta=meta, opening=opening, columns=[c["name"] for c in cols],
               rows=rows, subtotals=subtotals, problems=problems)
    json.dump(out, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"[{a.engine}] rows={len(rows)} subtotal_lines={len(subtotals)} meta={meta} opening={opening!r}")
    if problems:
        print(f"PROBLEMS ({len(problems)}):")
        for p in problems[:60]:
            print("  ", p)
        sys.exit(2)
    print("OK: every line accounted for")


if __name__ == "__main__":
    main()
