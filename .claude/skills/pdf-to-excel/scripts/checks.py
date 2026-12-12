"""Arithmetic proof checks on rows.json (independent of Excel). Exact Decimal maths.

  python -I checks.py <rows.json> <checks.json>

Checks (each only when configured in the spec):
  * exactly_one       - e.g. every row has exactly one of Debit / Credit
  * running_balance   - prev balance + plus cols - minus cols == printed balance, EVERY row
  * subtotals         - every printed subtotal/brought-forward/total line equals the sums
Exit 1 if anything fails. With no arithmetic configured, says so: proof then rests on
engine agreement + display check + visual verification.
"""
import sys as _sys
for _st in (_sys.stdout, _sys.stderr):
    _st.reconfigure(encoding="utf-8", errors="replace")  # python -I ignores PYTHONIOENCODING; Windows console is cp1252
import sys, os, json
from decimal import Decimal
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cellfmt import parse_amount


def main():
    src, out = sys.argv[1], sys.argv[2]
    R = json.load(open(src, encoding="utf-8"))
    spec, cols, rows = R["spec"], R["columns"], R["rows"]
    dr = spec.get("dr_negative", True)
    idx = {c: i for i, c in enumerate(cols)}
    amt = lambda s: parse_amount(s, dr)[0] if s else Decimal(0)
    res = dict(rows=len(rows), failures=[], checks=[])

    def fail(msg):
        res["failures"].append(msg)

    for grp in spec.get("exactly_one", []):
        bad = [i + 1 for i, r in enumerate(rows) if sum(bool(r["cells"][idx[c]]) for c in grp) != 1]
        res["checks"].append(f"exactly one of {grp}: {len(rows) - len(bad)}/{len(rows)} rows OK")
        for b in bad[:20]: fail(f"row {b}: not exactly one of {grp}")

    rb = spec.get("running_balance")
    opening = amt(R["opening"]) if R.get("opening") else None
    bal_after = []
    if rb:
        bi = idx[rb["balance"]]
        sg = rb.get("signed")  # {"amount": col, "type": col, "plus": ["CR"], "minus": ["DR"]}

        def delta(c, rown):
            if sg:
                t = c[idx[sg["type"]]].strip()
                if t in sg["plus"]: return amt(c[idx[sg["amount"]]])
                if t in sg["minus"]: return -amt(c[idx[sg["amount"]]])
                fail(f"row {rown}: {sg['type']} value {t!r} is neither {sg['plus']} nor {sg['minus']}")
                return Decimal(0)
            return sum(amt(c[idx[k]]) for k in rb.get("plus", [])) - sum(amt(c[idx[k]]) for k in rb.get("minus", []))

        if sg:
            res["checks"].append(f"{sg['type']} is one of {sg['plus'] + sg['minus']} on every row (else listed as failure)")
        newest_first = rb.get("order") == "newest_first"
        order = list(range(len(rows)))[::-1] if newest_first else list(range(len(rows)))
        cur = opening
        if cur is None and rows:
            k0 = order[0]; r0 = rows[k0]["cells"]
            cur = amt(r0[bi]) - delta(r0, k0 + 1)
            res["checks"].append(f"opening balance NOT printed - derived from the {'last (oldest)' if newest_first else 'first'} row, so that row's balance is unproven")
        res["opening"] = str(cur) if cur is not None else None
        bal_after = [None] * len(rows)
        breaks = 0
        for i in order:
            r = rows[i]; c = r["cells"]
            cur = cur + delta(c, i + 1)
            if cur != amt(c[bi]):
                breaks += 1
                fail(f"running balance break at row {i+1} p{r['page']}: computed {cur} printed {c[bi]!r}")
                cur = amt(c[bi])
            bal_after[i] = cur
        res["checks"].append(f"running balance{' (rows newest first)' if newest_first else ''}: {len(rows) - breaks}/{len(rows)} rows OK")
        res["closing"] = str(bal_after[order[-1]]) if rows else None
        if sg:
            res["total_plus"] = str(sum(amt(r["cells"][idx[sg["amount"]]]) for r in rows if r["cells"][idx[sg["type"]]].strip() in sg["plus"]))
            res["total_minus"] = str(sum(amt(r["cells"][idx[sg["amount"]]]) for r in rows if r["cells"][idx[sg["type"]]].strip() in sg["minus"]))
            if Decimal(res["opening"]) + Decimal(res["total_plus"]) - Decimal(res["total_minus"]) != Decimal(res["closing"]):
                fail("opening + credits - debits != closing")
            else:
                res["checks"].append(f"opening {res['opening']} + {sg['plus']} {res['total_plus']} - {sg['minus']} {res['total_minus']} = closing {res['closing']}")

    sub_specs = {s["name"]: s for s in spec.get("subtotals", [])}
    ok = tot = 0
    last_pos = {}
    for s in R["subtotals"]:
        ss = sub_specs[s["name"]]
        n = s["after_row"]
        start = last_pos.get(s["name"], 0) if ss.get("kind", "cumulative") == "since_last" else 0
        last_pos[s["name"]] = n
        for grp, target in ss.get("map", {}).items():
            printed = s["values"].get(grp, "")
            if target == "__balance__":
                if not rb: raise SystemExit("subtotal maps __balance__ but no running_balance configured")
                if rb.get("order") == "newest_first": raise SystemExit("__balance__ subtotals not supported with newest_first")
                exp = bal_after[n - 1] if n > 0 else opening
            else:
                exp = sum(amt(r["cells"][idx[target]]) for r in rows[start:n])
                io = ss.get("include_opening")
                if io and opening is not None and start == 0:
                    if opening > 0 and io.get("if_positive") == target: exp += opening
                    if opening < 0 and io.get("if_negative") == target: exp += -opening
            tot += 1
            if amt(printed) == exp:
                ok += 1
            else:
                fail(f"subtotal '{s['name']}' p{s['page']} after row {n}: {grp}->{target} printed {printed!r} computed {exp}")
    if tot:
        res["checks"].append(f"printed subtotal/total figures: {ok}/{tot} match ({len(R['subtotals'])} lines)")
    res["arithmetic_proof"] = bool(rb or tot)
    if not res["arithmetic_proof"]:
        res["checks"].append("NO arithmetic in this PDF to prove against - rely on engine agreement + display + visual checks")
    json.dump(res, open(out, "w", encoding="utf-8"), indent=1)
    for c in res["checks"]: print(" -", c)
    if res["failures"]:
        print(f"FAILURES ({len(res['failures'])}):"); [print("  ", f) for f in res["failures"][:40]]
        sys.exit(1)
    print("ALL ARITHMETIC CHECKS PASSED")


if __name__ == "__main__":
    main()
