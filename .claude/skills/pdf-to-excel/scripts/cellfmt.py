"""Convert printed strings into (value, Excel number format) so Excel DISPLAYS exactly what the PDF prints.

Amounts: the format is generated from the printed string itself (digit count, literal commas,
decimals, minus/parentheses, prefixes like Rs./currency, suffixes like CR/DR), so e.g.
  "1,01,000.00" -> 101000      shown 1,01,000.00
  "12,995.56DR" -> -12995.56   shown 12,995.56DR (no minus sign)
  "(1,234.50)"  -> -1234.5     shown (1,234.50)
Values are exact Decimals; Excel stores doubles, so at most 15 significant digits are allowed.
"""
import re, datetime as dt
from decimal import Decimal

AMT_RE = re.compile(
    r"^(?P<pre>(?:[^\d(\-.]|\.(?!\d))*?)(?P<lp>\()?(?P<lm>-)?(?P<num>\d[\d,]*(?:\.\d+)?|\.\d+)(?P<rm>-)?(?P<rp>\))?"
    r"(?P<sp>\s*)(?P<post>[A-Za-z]*)$")
NEG_SUFFIXES = {"DR", "D", "DB"}


def _lit(s):
    return "".join("\\" + ch for ch in s)


def parse_amount(printed, dr_negative=True):
    """Return (Decimal value, excel_format). Raises ValueError if not a clean amount."""
    s = printed.strip()
    m = AMT_RE.match(s)
    if not m:
        raise ValueError(f"not an amount: {printed!r}")
    g = m.groupdict()
    if bool(g["lp"]) != bool(g["rp"]) or (g["lm"] and g["rm"]):
        raise ValueError(f"unbalanced sign markers: {printed!r}")
    num = g["num"]
    ip, dp = (num.split(".") + [None])[:2] if "." in num else (num, None)
    if ip and (ip.startswith(",") or ip.endswith(",") or ",," in ip):
        raise ValueError(f"bad grouping: {printed!r}")
    digits = (ip or "").replace(",", "") + (dp or "")
    if len(digits.lstrip("0")) > 15:
        raise ValueError(f"more than 15 significant digits (Excel limit): {printed!r}")
    val = Decimal((ip or "0").replace(",", "") + ("." + dp if dp is not None else ""))
    neg = bool(g["lp"] or g["lm"] or g["rm"] or (dr_negative and g["post"].upper() in NEG_SUFFIXES))
    if neg:
        val = -val
    pat = "".join("\\," if ch == "," else "0" for ch in (ip or "")) + ("." + "0" * len(dp) if dp is not None else "")
    sec = (_lit(g["pre"]) + ("\\(" if g["lp"] else "") + ("\\-" if g["lm"] else "") + pat +
           ("\\-" if g["rm"] else "") + ("\\)" if g["rp"] else "") + _lit(g["sp"]) + _lit(g["post"]))
    # identical positive and negative sections: Excel adds no automatic minus in section 2
    return val, sec + ";" + sec


def is_indian(printed):
    """True if the printed number uses Indian lakh/crore grouping (a 2-digit middle group, e.g. 1,01,000)."""
    groups = re.sub(r"[^\d,]", "", printed.strip().split(".")[0]).split(",")
    return any(len(g) == 2 for g in groups[1:-1])


_DATE_MAP = [("%-d", "d"), ("%-m", "m"), ("%d", "dd"), ("%m", "mm"), ("%Y", "yyyy"), ("%y", "yy"), ("%b", "mmm"), ("%B", "mmmm"),
             ("%H", "hh"), ("%M", "mm"), ("%S", "ss")]


def date_excel_format(pyfmt):
    out, i = "", 0
    while i < len(pyfmt):
        if pyfmt[i] == "%":
            code = pyfmt[i:i + 3] if pyfmt[i + 1:i + 2] == "-" else pyfmt[i:i + 2]
            rep = dict(_DATE_MAP).get(code)
            if rep is None:
                raise ValueError(f"unsupported date code {code}")
            out += rep; i += len(code)
        else:
            out += "\\" + pyfmt[i]; i += 1
    return out


def parse_date(printed, pyfmt):
    # "%-d" / "%-m" = day/month printed WITHOUT a leading zero (Excel "d"/"m"). strptime accepts
    # unpadded numbers for %d/%m, so parse with those and then require an exact round trip.
    p = printed.strip()
    if "%-" not in pyfmt:
        return dt.datetime.strptime(p, pyfmt)
    d = dt.datetime.strptime(p, pyfmt.replace("%-", "%"))
    back = pyfmt.replace("%-d", str(d.day)).replace("%-m", str(d.month))
    if d.strftime(back) != p:
        raise ValueError(f"date {p!r} does not print as {pyfmt!r} (leading zero?)")
    return d


# Formats for formula cells on Summary/Monthly sheets (values unknown at build time).
WESTERN = "#,##0.00;-#,##0.00;0.00"
IND_POS = r"[>=10000000]##\,##\,##\,##0.00;[>=100000]##\,##\,##0.00;##,##0.00"


def summary_format(expected_value, indian, decimals=2):
    """Pick a display format for a formula cell given its (python-computed) expected value."""
    if not indian:
        d = "." + "0" * decimals if decimals else ""
        return f"#,##0{d};-#,##0{d};0{d}"
    if expected_value is None or expected_value >= 0:
        return IND_POS
    # negative Indian: conditional sections suppress the automatic minus, so add it literally
    return r"[<=-10000000]\-##\,##\,##\,##0.00;[<=-100000]\-##\,##\,##0.00;##,##0.00"
