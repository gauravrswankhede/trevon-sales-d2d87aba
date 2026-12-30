"""Turn the Corporate P&L workbook into pl.json for the P&L dashboard.

Usage: python3 build_pl.py "<Corporate P&L 2026-27.xlsx>" <out/pl.json> [--fallback <previous pl.json>]

The month columns are read from each sheet's header row, so the script keeps
working as the accounts team adds months. A month whose header says
"Estimated" (or, in the unit sheet, the month after the last month that the
Corporate P&L calls actual) is treated as the estimate.

Units are found by name in column B, not by fixed row, so rows can move.

With --fallback, a unit whose plan months come out empty (for example because
the workbook's links to another file show #REF!) keeps the plan figures from
the previous pl.json; those units are listed in "plan_from_previous".

The workbook must have cached values (save it in Excel / Google Sheets, or
recalculate it with LibreOffice) because formulas are read as their values.
All money is in Rs. lakh, as in the workbook.
"""
import json
import re
import sys
from datetime import datetime, timezone, timedelta

import openpyxl

UNITS = [  # short name, words that identify the unit in column B, model
    ("Haldwani", "haldwani", "Leased"), ("Ranchi", "ranchi", "Leased"), ("Gwalior", "gwalior", "Leased"),
    ("Delhi", "delhi", "Leased"), ("Gurugram", "gurugram", "Leased"),
    ("Chakrata", "chakrata", "Managed"), ("Dhanbad", "dhanbad", "Managed"), ("Goa", "goa", "Managed"),
]
MON = {m: i + 1 for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split())}


def month_key(x):
    """Header cell -> 'YYYY-MM' (or None)."""
    if isinstance(x, datetime):
        return x.strftime("%Y-%m")
    if isinstance(x, str):
        s = x.strip().lower()
        m = re.match(r"(\d{4})-(\d{2})", s)
        if m:
            return f"{m.group(1)}-{m.group(2)}"
        m = re.match(r"([a-z]{3})[a-z]*[-\s']*(\d{2,4})", s)
        if m and m.group(1) in MON:
            y = int(m.group(2))
            y = y + 2000 if y < 100 else y
            return f"{y}-{MON[m.group(1)]:02d}"
    return None


def header(ws, row, first_col):
    """{column letter: (month, is_estimate)} for the month columns of a header row."""
    out = {}
    for c in range(first_col, ws.max_column + 1):
        x = ws.cell(row, c).value
        k = month_key(x)
        if k:
            out[openpyxl.utils.get_column_letter(c)] = (k, isinstance(x, str) and "estim" in x.lower())
    return out


def v(ws, ref):
    x = ws[ref].value
    if isinstance(x, (int, float)):
        return round(float(x), 4)
    return None


def find_rows(ws, col="B", start=1):
    """Row of each unit's first line, found by name in column B."""
    rows = {}
    for r in range(start, ws.max_row + 1):
        name = str(ws[f"{col}{r}"].value or "").lower()
        for short, key, _ in UNITS:
            if key in name and short not in rows:
                rows[short] = r
    return rows


def label_rows(ws, r0, label_col):
    """Rows of Revenue / Expenses / Fees under a unit's first row."""
    out = {}
    for r in range(r0, r0 + 4):
        lab = str(ws[f"{label_col}{r}"].value or "").strip().lower()
        for key in ("rev", "exp", "fee"):
            if lab.startswith(key) and key not in out:
                out[key] = r
    return out


def find_label(ws, text, col="A"):
    for r in range(1, ws.max_row + 1):
        if str(ws[f"{col}{r}"].value or "").strip().lower().startswith(text.lower()):
            return r
    return None


def main():
    wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
    u = wb["Unit Conso Actual 26-27"]
    e = wb["Estimated P&L for 6 Months"]
    c = wb["Corporate P&L"]

    # Months: the Corporate P&L header says which month is the estimate.
    ch = header(c, 5, 2)
    corp_cols = list(ch)
    months = [ch[k][0] for k in corp_cols]
    est = [i for i, k in enumerate(corp_cols) if ch[k][1]]
    estimate_from = est[0] if est else len(months)

    uh = header(u, 5, 6)
    ucol = {m: col for col, (m, _) in uh.items()}
    act_cols = [ucol.get(m) for m in months]
    eh = header(e, 5, 5)
    plan_cols = list(eh)
    plan_months = [eh[k][0] for k in plan_cols]

    def row(ws, cols, r):
        return [v(ws, f"{col}{r}") if col and r else None for col in cols]

    urows, erows = find_rows(u), find_rows(e)
    units = []
    for short, _, model in UNITS:
        r = urows.get(short)
        if not r:
            continue
        lr = label_rows(u, r, "E")
        er = erows.get(short)
        el = label_rows(e, er, "D") if er else {}
        x = {
            "short": short, "name": u[f"B{r}"].value, "rooms": v(u, f"C{r}"),
            "status": u[f"D{r}"].value, "model": model,
            "rev": row(u, act_cols, lr.get("rev")), "exp": row(u, act_cols, lr.get("exp")),
            "fee": row(u, act_cols, lr.get("fee")) if model == "Managed" else None,
            "plan_rev": row(e, plan_cols, el.get("rev")), "plan_exp": row(e, plan_cols, el.get("exp")),
            "plan_fee": row(e, plan_cols, el.get("fee")) if model == "Managed" else None,
        }
        units.append(x)

    def crow(text):
        r = find_label(c, text)
        return row(c, corp_cols, r)

    corp = {
        "lease_gop": crow("GOP From Lease"),
        "income": {
            "Management fees, hotels": crow("Management Fees - Hotels"),
            "Management fees, clubs": crow("Management Fees - Clubs"),
            "Manpower supply (ATS)": crow("Manpower Supply") if find_label(c, "Manpower Supply") else crow("Mampower"),
        },
        "expense": {
            "Corporate staff salary": crow("Corporate Staff Salary"),
            "ATS manpower": crow("ATS - Manpower"),
            "Sales & marketing": crow("Sales & Marketing"),
            "Travelling": crow("Travelling"),
            "Other office expenses": crow("Other Office"),
            "Professional fees": crow("Professional Fees"),
            "Laptop & computer rental": crow("Laptop"),
        },
        "surplus": crow("Surplus"),
        "preopening": {},
    }
    r = find_label(c, "Pre-Opening")
    if r:
        for rr in range(r + 2, c.max_row + 1):
            name = str(c[f"A{rr}"].value or "").strip()
            if not name or name.lower().startswith("total"):
                break
            corp["preopening"][name] = row(c, corp_cols, rr)

    fr = {lab: find_label(e, lab, "B") for lab in ("Total Income from Other", "Estimated Corporate")}
    forecast = {
        "other_fees": row(e, plan_cols, fr["Total Income from Other"]),
        "corp_exp": row(e, plan_cols, fr["Estimated Corporate"]),
    }
    # The plan from the estimate month on, for the sales page (its months + f_months[1:] = the year).
    f_months = [m for m in plan_months if m >= months[min(estimate_from, len(months) - 1)]]
    k0 = plan_months.index(f_months[0]) if f_months else len(plan_months)
    for x in units:
        x["f_rev"] = x["plan_rev"][k0:]
        x["f_exp"] = x["plan_exp"][k0:]
        x["f_fee"] = x["plan_fee"][k0:] if x["plan_fee"] else None

    ist = timezone(timedelta(hours=5, minutes=30))
    data = {
        "generated_at": datetime.now(ist).strftime("%Y-%m-%d %H:%M IST"),
        "source": "Corporate P&L 2026-27.xlsx",
        "months": months, "estimate_from": estimate_from,
        "f_months": f_months, "plan_months": plan_months,
        "units": units, "corp": corp, "forecast": forecast,
    }
    if "--fallback" in sys.argv:
        prev = json.load(open(sys.argv[sys.argv.index("--fallback") + 1]))
        old = {x["short"]: x for x in prev.get("units", [])}
        kept = []
        for x in units:
            o = old.get(x["short"])
            if o and all(val is None for val in (x["plan_rev"] or [])) and any(val is not None for val in (o.get("plan_rev") or o.get("f_rev") or [])):
                for k in ("plan_rev", "plan_exp", "plan_fee", "f_rev", "f_exp", "f_fee"):
                    if k in o:
                        x[k] = o.get(k)
                kept.append(x["short"])
        data["plan_from_previous"] = kept
        data["plan_previous_generated_at"] = prev.get("generated_at")
        if kept:
            print("plan kept from previous pl.json for: " + ", ".join(kept))
    json.dump(data, open(sys.argv[2], "w"), ensure_ascii=False, separators=(",", ":"))
    print(f"months {months[0]}..{months[-1]}, estimate from {months[estimate_from] if estimate_from < len(months) else 'none'}")
    print(f"wrote {len(units)} units to {sys.argv[2]}")


if __name__ == "__main__":
    main()
