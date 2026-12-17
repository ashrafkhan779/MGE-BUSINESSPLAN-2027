#!/usr/bin/env python3
"""
convert.py - turn the MGE business-plan workbook into data.json for the dashboard.

Usage
    python convert.py MGE_Business_Plan2027.xlsx                 # writes data.json
    python convert.py plan.xlsx -o data.json --embed index.html  # also refresh the copy inside index.html
    python convert.py --embed-only data.json index.html          # push an edited data.json into index.html

Only the INPUT cells are read (targets, actuals, order in hand, COGS, opex, customer
details). Everything the workbook calculates with formulas - totals, variances, gross
profit, net profit, carry forward - is recalculated by the dashboard, so the two
cannot drift apart.

Requires: Python 3.8+ and openpyxl  (pip install openpyxl)
"""
import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
EMBED_RE = re.compile(
    r'(<script id="embedded-data" type="application/json">)(.*?)(</script>)', re.S
)

DEFAULT_ALERTS = {
    "coverageWarnPct": 60,      # sales covered by orders below this % of target -> alert
    "minGpPct": 20,             # a month's supply gross margin below this -> alert
    "concentrationPct": 25,     # one customer above this share of OIT target -> alert
    "monthShortfallPct": 50,    # a month's sales below this % of its target -> alert
    "conversionWarnPct": 60,    # share of OIT target that must be billed in-year above this -> alert
}


# ----------------------------------------------------------------------------- helpers
def norm(s):
    return re.sub(r"[^a-z0-9%]+", " ", str(s or "").lower()).strip()


def safe_formula(text):
    """Evaluate plain-arithmetic formulas such as '=300000' or '=1400000+1200000'."""
    body = str(text).lstrip("=").strip()
    if not re.fullmatch(r"[0-9+\-*/(). ]+", body):
        return None
    try:
        return float(eval(body, {"__builtins__": {}}, {}))  # digits and operators only
    except Exception:
        return None


def num(cached, raw=None):
    """Number or None. Blank stays None so 'not entered' is kept apart from zero."""
    v = cached
    if v is None and isinstance(raw, str) and raw.startswith("="):
        v = safe_formula(raw)
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 4)
    try:
        return round(float(str(v).replace(",", "")), 4)
    except ValueError:
        return None


def text(v):
    if v is None:
        return ""
    return re.sub(r"[ \t]+", " ", str(v)).strip()


def find_sheet(wb, *needles, exclude=()):
    for ws in wb.worksheets:
        n = norm(ws.title)
        if all(k in n for k in needles) and not any(k in n for k in exclude):
            return ws
    return None


def header_map(ws):
    """{normalised header text: column index} from row 1."""
    out = {}
    for c in ws[1]:
        if c.value is not None:
            out[norm(c.value)] = c.column
    return out


def col(headers, *needles, exclude=()):
    for h, idx in headers.items():
        if all(k in h for k in needles) and not any(k in h for k in exclude):
            return idx
    return None


def month_rows(ws, month_col):
    """{month index: row number} for rows whose month cell is Jan..Dec."""
    rows = {}
    for r in range(2, ws.max_row + 1):
        v = text(ws.cell(r, month_col).value)[:3].title()
        if v in MONTHS and MONTHS.index(v) not in rows:
            rows[MONTHS.index(v)] = r
    return rows


class Book:
    """Reads cached values first, falls back to simple arithmetic formulas."""

    def __init__(self, path):
        import openpyxl

        self.values = openpyxl.load_workbook(path, data_only=True)
        self.raw = openpyxl.load_workbook(path, data_only=False)

    def n(self, ws, r, c):
        if c is None:
            return None
        return num(ws.cell(r, c).value, self.raw[ws.title].cell(r, c).value)

    def t(self, ws, r, c):
        if c is None:
            return ""
        return text(ws.cell(r, c).value)


# ----------------------------------------------------------------------------- readers
def read_oit_monthly(bk, warn):
    ws = find_sheet(bk.values, "oit", "month")
    if ws is None:
        warn("Sheet 'OIT ... Month Wise' not found - monthly OIT left empty.")
        return [dict(month=m, targetSupply=None, actualSupply=None, targetService=None, actualService=None) for m in MONTHS]
    h = header_map(ws)
    cm = col(h, "month") or 2
    rows = month_rows(ws, cm)
    cs = dict(
        targetSupply=col(h, "target", "supply"), actualSupply=col(h, "actual", "supply"),
        targetService=col(h, "target", "service"), actualService=col(h, "actual", "service"),
    )
    out = []
    for i, m in enumerate(MONTHS):
        r = rows.get(i)
        out.append({"month": m, **{k: (bk.n(ws, r, c) if r else None) for k, c in cs.items()}})
    return out


def read_customers(bk, warn):
    ws = find_sheet(bk.values, "customer")
    if ws is None:
        warn("Sheet 'OIT ... Customer wise' not found - customer list left empty.")
        return []
    h = header_map(ws)
    c_name = col(h, "customers") or col(h, "customer", exclude=("type",)) or 2
    cs = dict(
        targetSupply=col(h, "target", "supply"), actualSupply=col(h, "actual", "supply"),
        targetService=col(h, "target", "service"), actualService=col(h, "actual", "service"),
    )
    c_prod, c_serv = col(h, "supply", "product"), col(h, "services", "offered") or col(h, "service", "offered")
    c_rem, c_type = col(h, "remark"), col(h, "customer", "type")
    out, last_type = [], ""
    for r in range(2, ws.max_row + 1):
        name = bk.t(ws, r, c_name)
        if not name or norm(name) in ("total", "grand total"):
            continue
        ctype = bk.t(ws, r, c_type).upper() or last_type or "UNCLASSIFIED"
        last_type = ctype
        out.append({
            "id": len(out) + 1,
            "name": name,
            "type": re.sub(r"\s+", " ", ctype),
            **{k: bk.n(ws, r, c) for k, c in cs.items()},
            "products": bk.t(ws, r, c_prod) if c_prod else "",
            "services": bk.t(ws, r, c_serv) if c_serv else "",
            "remarks": bk.t(ws, r, c_rem) if c_rem else "",
        })
    return out


def read_sales(bk, warn):
    ws = find_sheet(bk.values, "sales")
    blank = [dict(month=m, targetSupply=None, oihSupply=None, oitSupply=None,
                  targetService=None, oihService=None, oitService=None) for m in MONTHS]
    if ws is None:
        warn("Sheet 'SALES TARGET' not found - sales left empty.")
        return blank
    h = header_map(ws)
    rows = month_rows(ws, col(h, "month") or 2)
    cs = dict(
        targetSupply=col(h, "target", "supply"), oihSupply=col(h, "oih", "supply"), oitSupply=col(h, "oit", "supply"),
        targetService=col(h, "target", "service"), oihService=col(h, "oih", "service"), oitService=col(h, "oit", "service"),
    )
    for k, c in cs.items():
        if c is None:
            warn(f"SALES TARGET: column for '{k}' not found.")
    out = []
    for i, m in enumerate(MONTHS):
        r = rows.get(i)
        out.append({"month": m, **{k: (bk.n(ws, r, c) if r else None) for k, c in cs.items()}})
    return out


def read_billing(bk, warn):
    ws = find_sheet(bk.values, "billing")
    rows_out = [dict(month=m, supplyCogs=None, serviceCogs=None) for m in MONTHS]
    settings = {"opexAnnual": None, "serviceGpEstimate": 0}
    if ws is None:
        warn("Sheet 'BILLING' not found - COGS and opex left empty.")
        return rows_out, settings
    h = header_map(ws)
    rows = month_rows(ws, col(h, "month") or 1)
    c_sc, c_vc = col(h, "supply", "cogs"), col(h, "service", "cogs")
    c_vgp = col(h, "service", "gp", exclude=("%",))
    c_opex = col(h, "opex")
    for i in range(12):
        r = rows.get(i)
        if r:
            rows_out[i]["supplyCogs"] = bk.n(ws, r, c_sc)
            rows_out[i]["serviceCogs"] = bk.n(ws, r, c_vc)
    total_row = None
    for r in range(2, ws.max_row + 1):
        if norm(ws.cell(r, 1).value) == "total":
            total_row = r
    if total_row:
        settings["opexAnnual"] = bk.n(ws, total_row, c_opex)
        monthly_service_gp = any(bk.n(ws, rows[i], c_vgp) for i in rows) if c_vgp else False
        est = bk.n(ws, total_row, c_vgp) if c_vgp else None
        # the workbook types a lump-sum service GP on the Total row when no monthly service COGS exists
        if est and not monthly_service_gp and not any(x["serviceCogs"] for x in rows_out):
            settings["serviceGpEstimate"] = est
    if settings["opexAnnual"] is None and c_opex:
        monthly = [bk.n(ws, rows[i], c_opex) or 0 for i in rows]
        settings["opexAnnual"] = round(sum(monthly), 2) or None
    return rows_out, settings


# ----------------------------------------------------------------------------- build / check
def s(rows, key):
    return sum((r.get(key) or 0) for r in rows)


def build(path, company, currency, year):
    msgs = []
    bk = Book(path)
    oit = read_oit_monthly(bk, msgs.append)
    customers = read_customers(bk, msgs.append)
    sales = read_sales(bk, msgs.append)
    billing, bset = read_billing(bk, msgs.append)

    if year is None:
        m = re.search(r"(20\d{2})", " ".join(ws.title for ws in bk.values.worksheets) + " " + Path(path).name)
        year = int(m.group(1)) if m else dt.date.today().year

    data = {
        "meta": {
            "schema": 1,
            "company": company,
            "short": "".join(w[0] for w in company.split()[:3]).upper(),
            "title": f"Business Plan {year}",
            "planYear": year,
            "currency": currency,
            "source": Path(path).name,
            "convertedAt": dt.datetime.now().replace(microsecond=0).isoformat(),
        },
        "settings": {
            "opexAnnual": bset["opexAnnual"] or 0,
            "serviceGpEstimate": bset["serviceGpEstimate"] or 0,
            "alerts": dict(DEFAULT_ALERTS),
        },
        "months": MONTHS,
        "oitMonthly": oit,
        "customers": customers,
        "sales": sales,
        "billing": billing,
    }

    # control totals, printed so a conversion can be checked against the workbook at a glance
    oit_m = s(oit, "targetSupply") + s(oit, "targetService")
    oit_c = s(customers, "targetSupply") + s(customers, "targetService")
    sales_t = s(sales, "targetSupply") + s(sales, "targetService")
    sales_a = sum(s(sales, k) for k in ("oihSupply", "oitSupply", "oihService", "oitService"))
    report = [
        ("OIT target, month wise", oit_m),
        ("OIT target, customer wise", oit_c),
        ("Customers", len(customers)),
        ("Sales target", sales_t),
        ("Sales actual (OIH + OIT)", sales_a),
        ("Supply COGS", s(billing, "supplyCogs")),
        ("Service COGS", s(billing, "serviceCogs")),
        ("Opex (annual)", data["settings"]["opexAnnual"]),
        ("Service GP estimate (lump sum)", data["settings"]["serviceGpEstimate"]),
    ]
    if abs(oit_m - oit_c) > 1:
        msgs.append(f"OIT month-wise target ({oit_m:,.0f}) and customer-wise target ({oit_c:,.0f}) do not match.")
    return data, report, msgs


def embed(data, html_path):
    p = Path(html_path)
    html = p.read_text(encoding="utf-8")
    if not EMBED_RE.search(html):
        raise SystemExit(f"{html_path}: no <script id=\"embedded-data\"> block found.")
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    p.write_text(EMBED_RE.sub(lambda m: m.group(1) + payload + m.group(3), html, count=1), encoding="utf-8")


def main(argv=None):
    ap = argparse.ArgumentParser(description="Convert the business-plan workbook to data.json for the dashboard.")
    ap.add_argument("workbook", nargs="?", help="path to the .xlsx workbook")
    ap.add_argument("-o", "--out", default="data.json", help="output file (default: data.json)")
    ap.add_argument("--embed", metavar="INDEX_HTML", help="also write the data into index.html so it opens by double-click")
    ap.add_argument("--embed-only", nargs=2, metavar=("DATA_JSON", "INDEX_HTML"),
                    help="skip Excel; copy an existing data.json into index.html")
    ap.add_argument("--company", default="Meraki Global Energy")
    ap.add_argument("--currency", default="AED", help="currency label (the workbook does not state one)")
    ap.add_argument("--year", type=int, help="plan year (default: detected from sheet names)")
    a = ap.parse_args(argv)

    if a.embed_only:
        data = json.loads(Path(a.embed_only[0]).read_text(encoding="utf-8"))
        embed(data, a.embed_only[1])
        print(f"Embedded {a.embed_only[0]} into {a.embed_only[1]}")
        return 0
    if not a.workbook:
        ap.error("give the workbook path, or use --embed-only DATA_JSON INDEX_HTML")

    try:
        import openpyxl  # noqa: F401
    except ImportError:
        raise SystemExit("openpyxl is missing. Install it with:  pip install openpyxl")

    data, report, msgs = build(a.workbook, a.company, a.currency, a.year)
    Path(a.out).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote {a.out}")
    for label, v in report:
        print(f"  {label:<34}{v:>18,.2f}" if isinstance(v, float) else f"  {label:<34}{v:>18,}")
    for m in msgs:
        print("  ! " + m)
    if a.embed:
        embed(data, a.embed)
        print(f"Embedded the same data into {a.embed}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
