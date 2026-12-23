"""Step 3 of /close: compare the files with each other and list what does not agree.

  python scripts/match.py 2020-06

Reads work/<month>/*.csv, writes findings.json and to_code.csv (what still needs a GL account).
This script reports facts only. Claude decides what they mean in judgment.json.
"""
import csv
import json
import re
import sys
from calendar import monthrange
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def load(folder, name):
    with open(folder / name, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def key(number):
    """Invoice number without punctuation or padding zeros, so FE-0123 and FE123 agree."""
    return re.sub(r"(?<=[A-Z])0+", "", re.sub(r"[^A-Z0-9]", "", number.upper()))


def main(month):
    work = ROOT / "work" / month
    year, mon = map(int, month.split("-"))
    start, end = f"{month}-01", f"{month}-{monthrange(year, mon)[1]}"
    fiscal_start = f"{year if mon >= 7 else year - 1}-07-01"
    pays, opens, pdfs = (load(work, f) for f in ("payments.csv", "open_invoices.csv", "invoice_pdfs.csv"))
    bank, cash = load(work, "bank.csv"), load(work, "other_cash_activity.csv")
    out = defaultdict(list)

    groups = defaultdict(list)
    for r in opens:
        groups[(r["vendor"], key(r["invoice_number"]))].append(r)
    for g in groups.values():
        for r in g[1:]:
            keep = max(g, key=lambda x: len(x["invoice_number"]))
            extra = [x for x in g if x is not keep][0]
            out["duplicate_open_invoice"].append(dict(keep=keep["line_id"], extra=extra["line_id"], same_amount=keep["amount"] == extra["amount"]))
    alike = defaultdict(list)
    for r in opens:
        alike[(r["vendor"], r["amount"])].append(r)
    for g in alike.values():
        if len({key(r["invoice_number"]) for r in g}) > 1:
            out["same_vendor_same_amount"].append([r["line_id"] for r in g])

    by_key = {key(r["invoice_number"]): r for r in opens}
    for p in pdfs:
        r = by_key.get(key(p["invoice_number"]))
        if r is None:
            out["pdf_not_on_list"].append(dict(p, note="Compare the service period with the month end"))
            continue
        a, b = float(p["amount"]), float(r["amount"])
        if abs(a - b) > .005:
            out["amount_differs"].append(dict(line_id=r["line_id"], file=p["source_file"], pdf=a, listed=b,
                                              difference=round(b - a, 2), same_digits=sorted(f"{a:.2f}") == sorted(f"{b:.2f}"),
                                              divisible_by_9=round((b - a) * 100) % 9 == 0))
        for f in ("invoice_date", "department"):
            if p[f] != r[f]:
                out["field_differs"].append(dict(line_id=r["line_id"], file=p["source_file"], field=f, pdf=p[f], listed=r[f]))
    seen = {key(p["invoice_number"]) for p in pdfs}
    out["june_invoice_without_pdf"] = [r["line_id"] for r in opens if start <= r["invoice_date"] <= end and key(r["invoice_number"]) not in seen]
    out["vendor_spellings"] = [dict(line_id=r["line_id"], raw=r["vendor_raw"], master=r["vendor"], score=r["vendor_score"])
                               for r in opens if r["vendor_raw"] != r["vendor"]]

    book = defaultdict(float)
    for r in pays:
        book[r["check_number"]] += float(r["amount"])
    for r in cash:
        book[r["reference"]] += float(r["amount"])
    # Checks leave the account, so their sign flips.
    for r in {p["check_number"] for p in pays}:
        book[r] = -book[r]
    cleared = {r["reference"]: float(r["amount"]) for r in bank}
    out["in_book_not_bank"] = [dict(reference=k, amount=round(v, 2)) for k, v in book.items() if k not in cleared]
    out["in_bank_not_book"] = [dict(reference=k, amount=v, description=next(b["description"] for b in bank if b["reference"] == k))
                               for k, v in cleared.items() if k not in book]
    out["bank_amount_differs"] = [dict(reference=k, book=round(v, 2), bank=cleared[k]) for k, v in book.items()
                                  if k in cleared and abs(cleared[k] - v) > .005]

    out["prior_year_invoice_paid"] = [dict(line_id=r["line_id"], vendor=r["vendor"], invoice_date=r["invoice_date"], amount=float(r["amount"]))
                                      for r in pays if r["invoice_date"] < fiscal_start]
    out["dated_after_payment"] = [dict(line_id=r["line_id"], vendor=r["vendor"], invoice_date=r["invoice_date"], paid=r["paid_date"], amount=float(r["amount"]))
                                  for r in pays if r["invoice_date"] > r["paid_date"]]
    out["credits"] = [dict(line_id=r["line_id"], vendor=r["vendor"], amount=float(r["amount"])) for r in pays if float(r["amount"]) < 0]
    dup = defaultdict(list)
    for r in pays:
        dup[tuple(r[c] for c in ("vendor", "invoice_number", "amount", "city_object", "cost_center"))].append(r["line_id"])
    out["repeated_payment_line"] = [v for v in dup.values() if len(v) > 1]
    run = defaultdict(set)
    for r in pays:
        if float(r["invoice_total"]) >= 100:
            run[(r["vendor"], r["invoice_total"], r["invoice_date"])].add(r["invoice_number"])
    out["same_total_different_invoice"] = [dict(vendor=k[0], total=float(k[1]), date=k[2], invoices=sorted(v)) for k, v in run.items() if len(v) > 1]

    combos = defaultdict(lambda: [0, 0.0])
    for r in pays:
        big = "5000+" if float(r["invoice_total"]) >= 5000 else "<5000"
        c = combos[(r["vendor"], r["city_object"], r["cost_center"], big)]
        c[0] += 1
        c[1] += float(r["amount"])
    with open(work / "to_code.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["vendor", "city_object", "cost_center", "invoice_size", "lines", "amount"])
        w.writerows([*k, n, round(a, 2)] for k, (n, a) in sorted(combos.items()))
    (work / "findings.json").write_text(json.dumps(out, indent=1))
    print(json.dumps(out, indent=1))


if __name__ == "__main__":
    main(sys.argv[1])
