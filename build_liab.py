"""Turn the accounts team's "Total Liabilities" workbook into liab.json.

Usage: python3 build_liab.py "<Total Liabilities.xls or .xlsx>" <out/liab.json>

Sheet2 is the summary (one row per unit: salary, vendor dues by month, lease,
total). Sheet1 holds the detail per unit (vendor by vendor). The script
- reads the summary as the accounts team wrote it,
- adds back amounts that Sheet1 holds as text (Excel leaves those out of its
  totals), and lists them under "fixes",
- lists the largest creditors and the statutory dues (EPF, ESIC, TDS, GST),
- flags detail blocks whose row totals don't match their month columns.
All money in rupees.
"""
import json
import re
import sys
from datetime import datetime, timedelta, timezone

UNIT_KEYS = [("gurgaon", "Gurugram"), ("gurugram", "Gurugram"), ("haldwani", "Haldwani"), ("ranchi", "Ranchi"),
             ("gwalior opex", "Gwalior (opex)"), ("gwalior", "Gwalior"), ("delhi", "Delhi"), ("corporate", "Corporate")]
STAT = re.compile(r"\b(epf|pf|esic|tds|gst)\b", re.I)
MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()


def load(path):
    """Return {sheet name: 2-D list of cell values}."""
    if path.lower().endswith(".xls"):
        import xlrd
        b = xlrd.open_workbook(path)
        return {s.name: [[s.cell_value(r, c) for c in range(s.ncols)] for r in range(s.nrows)] for s in b.sheets()}
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    return {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets}


def unit_of(text):
    t = str(text or "").strip().lower()
    for k, name in UNIT_KEYS:
        if t.startswith(k):
            return name
    return None


def num(x):
    """(value, was_text): numbers, and numbers typed as text."""
    if isinstance(x, bool) or x in (None, ""):
        return None, False
    if isinstance(x, (int, float)):
        return float(x), False
    s = str(x).replace(",", "").strip()
    try:
        return float(s), True
    except ValueError:
        return None, False


def month_of(x):
    """Header cell -> 'YYYY-MM' for Excel serial dates, real dates or month words."""
    if isinstance(x, datetime):
        return x.strftime("%Y-%m")
    if isinstance(x, (int, float)) and 40000 < x < 60000:
        d = datetime(1899, 12, 30) + timedelta(days=int(x))
        return d.strftime("%Y-%m")
    s = str(x or "").strip().lower()
    for i, m in enumerate(MONTHS):
        if s.startswith(m):
            y = re.search(r"20\d\d", s) or re.match(r"[a-z]+[-\s']?(\d\d)\b", s)
            yr = int(y.group(1) if y.re.groups else y.group(0)) if y else (2027 if i < 3 else 2026)
            yr = yr + 2000 if yr < 100 else yr
            return f"{yr}-{i + 1:02d}"
    return None


def summary(rows):
    """Sheet2: header row with 'Unit', then one row per unit."""
    hr = next(i for i, r in enumerate(rows) if any(str(c).strip().lower() == "unit" for c in r))
    head = rows[hr]
    col = {str(h).strip().lower(): j for j, h in enumerate(head) if str(h).strip()}
    ucol = col["unit"]
    out = []
    for r in rows[hr + 1:]:
        name = str(r[ucol] or "").strip()
        if not name or name.lower().startswith("total"):
            continue
        u = {"unit": unit_of(name) or name, "label": name, "salary": 0.0, "lease": 0.0, "vendors": {}}
        for h, j in col.items():
            v, _ = num(r[j]) if j < len(r) else (None, False)
            if v is None:
                continue
            if h.startswith("salary"):
                u["salary"] = v
            elif h.startswith("lease"):
                u["lease"] = v
            elif h.startswith("vendor"):
                m = month_of(re.sub(r"^vendor of\s*", "", h).replace(".", ""))
                u["vendors"][m or h] = u["vendors"].get(m or h, 0) + v
            elif h.startswith("total"):
                u["sheet_total"] = v
        out.append(u)
    return out


def detail(rows):
    """Sheet1: blocks that start with a unit's name in column B and end at a TOTAL row."""
    blocks, cur = [], None
    for i, r in enumerate(rows):
        b = str(r[1] if len(r) > 1 else "").strip()
        u = unit_of(b)
        if u and (cur is None or cur["done"]):
            cur = {"unit": u, "months": {}, "total_col": None, "items": [], "done": False, "text_cells": [], "hdr": True}
            blocks.append(cur)
            for j, c in enumerate(r[2:], 2):  # the title row can carry the dates (Corporate)
                m = month_of(c)
                if m:
                    cur["months"][j] = m
                elif str(c).strip().lower() in ("total", "amount"):
                    cur["total_col"] = j
            continue
        if cur is None or cur["done"] or not b:
            continue
        if cur["hdr"] and (b.lower() in ("vendor name", "vendors name", "particulars") or b.lower().startswith("liab")):
            for j, c in enumerate(r[2:], 2):
                m = month_of(c)
                if m:
                    cur["months"][j] = m
                elif re.match(r"(total|amount)", str(c).strip().lower()):
                    cur["total_col"] = j
            continue
        cur["hdr"] = False
        if b.lower().startswith("total"):
            tv = num(r[cur["total_col"]])[0] if cur["total_col"] is not None and cur["total_col"] < len(r) else None
            cur["sheet_total"] = tv
            if cur["unit"] != "Corporate":
                cur["done"] = True
            continue
        by_m, txt = {}, 0.0
        for j, m in cur["months"].items():
            v, was_text = num(r[j]) if j < len(r) else (None, False)
            if v:
                by_m[m] = by_m.get(m, 0) + v
                if was_text:
                    txt += v
                    cur["text_cells"].append({"item": b, "month": m, "amount": v})
        tot = num(r[cur["total_col"]])[0] if cur["total_col"] is not None and cur["total_col"] < len(r) else None
        amount = sum(by_m.values()) if by_m else (tot or 0)
        if amount or tot:
            cur["items"].append({"item": b, "amount": round(amount, 2), "row_total": tot, "by_month": by_m,
                                 "statutory": bool(STAT.search(b))})
    return blocks


def main():
    sheets = load(sys.argv[1])
    names = list(sheets)
    summ = summary(sheets[next((n for n in names if n.lower() == "sheet2"), names[-1])])
    blocks = detail(sheets[next((n for n in names if n.lower() == "sheet1"), names[0])])

    fixes, mismatch = [], []
    for bl in blocks:
        for t in bl["text_cells"]:
            fixes.append({"unit": bl["unit"], **t})
        diff = [it for it in bl["items"] if it["row_total"] is not None and it["by_month"] and abs(it["row_total"] - it["amount"]) > 1]
        for it in diff:
            mismatch.append({"unit": bl["unit"], "item": it["item"], "months_sum": it["amount"], "row_total": it["row_total"]})

    # add back text amounts to the summary month they belong to
    for f in fixes:
        u = next((s for s in summ if s["unit"] == f["unit"]), None)
        if u is None:
            continue
        key = f["month"] if f["month"] in u["vendors"] else max(u["vendors"], key=lambda k: k <= f["month"], default=None)
        if key:
            u["vendors"][key] += f["amount"]
            u.setdefault("added_back", 0)
            u["added_back"] += f["amount"]

    for u in summ:
        u["vendor_total"] = round(sum(u["vendors"].values()), 2)
        u["total"] = round(u["salary"] + u["lease"] + u["vendor_total"], 2)
        bl = [b for b in blocks if b["unit"] == u["unit"]]
        items = [it for b in bl for it in b["items"]]
        u["statutory"] = round(sum(it["amount"] for it in items if it["statutory"]), 2)
        u["top"] = sorted(({"item": it["item"].strip(), "amount": it["amount"]} for it in items if not it["statutory"]),
                          key=lambda x: -x["amount"])[:8]
        u["detail_lines"] = len(items)

    creditors = sorted(({"unit": b["unit"], "item": it["item"].strip(), "amount": it["amount"], "statutory": it["statutory"]}
                        for b in blocks for it in b["items"]), key=lambda x: -x["amount"])
    ist = timezone(timedelta(hours=5, minutes=30))
    data = {
        "generated_at": datetime.now(ist).strftime("%Y-%m-%d %H:%M IST"),
        "source": "Total Liabilities.xls",
        "units": summ,
        "total": round(sum(u["total"] for u in summ), 2),
        "sheet_total": round(sum(u.get("sheet_total") or 0 for u in summ), 2),
        "top_creditors": creditors[:15],
        "statutory_total": round(sum(c["amount"] for c in creditors if c["statutory"]), 2),
        "fixes": fixes, "row_total_mismatch": mismatch,
    }
    json.dump(data, open(sys.argv[2], "w"), ensure_ascii=False, indent=1)
    print(f"wrote {len(summ)} units, total Rs {data['total']:,.0f} (sheet says Rs {data['sheet_total']:,.0f}) to {sys.argv[2]}")
    for f in fixes:
        print("  added back (typed as text):", f)
    for m in mismatch:
        print("  row total differs from its months:", m)


if __name__ == "__main__":
    main()
