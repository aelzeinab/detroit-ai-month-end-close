"""Compare a finished /close run with the answer key. Run this only after the run is complete.

  python scripts/score.py 2020-06
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main(month):
    work = ROOT / "work" / month
    judge = json.loads((work / "judgment.json").read_text())
    found = json.loads((work / "findings.json").read_text())
    log = {(s, r, c): v for s, r, c, v in json.loads((work / "results.json").read_text())}
    import csv
    opens = {r["line_id"]: r for r in csv.DictReader(open(work / "open_invoices.csv", encoding="utf-8"))}
    key = json.loads((ROOT / "docs" / "answer_key.json").read_text())
    entries = {}
    for e in judge["journal_entries"]:
        row = next(k[1] for k, v in log.items() if k[0] == "AI Review Log" and k[2] == 0 and v == e["id"])
        entries[e["id"]] = dict(e, amount=log[("AI Review Log", row, 13)])
    text = json.dumps(judge["exceptions"])

    def entry(kind, test):
        return next((e["id"] for e in entries.values() if e["kind"] == kind and test(e)), None)

    def near(a, b):
        return abs(float(a) - float(b)) < .005

    number = lambda e: opens[e["ref"]]["invoice_number"]
    rows, hits, used = [], 0, set()
    for k in key["errors"]:
        name, ref = k["error"], k["ref"]
        if name == "Duplicate invoice":
            hit = entry("duplicate", lambda e: number(e) in (ref, k["also"]) and near(e["amount"], k["amount"]))
        elif name == "Transposed amount":
            hit = entry("amount", lambda e: number(e) == ref and near(e["amount"], abs(k["right"] - k["wrong"])))
        elif name == "Miscoded expense":
            hit = entry("reclass", lambda e: number(e) == ref and k["right"] in (e["debit"], e["credit"]) and k["wrong"] in (e["debit"], e["credit"]))
        elif name == "Missing accrual":
            hit = entry("accrual", lambda e: e["ref"] == ref and e["debit"] == k["right"] and near(e["amount"], k["amount"]))
        elif name == "Unrecorded bank fee":
            hit = entry("bank", lambda e: near(e["amount"], k["amount"]))
        elif name == "Outstanding check":
            hit = next((x["id"] for x in judge["exceptions"] if ref in x["title"] and (near(x["amount"], k["amount"]) or f"{k['amount']:,.2f}" in x["reason"])), None)
        elif name == "Vendor name variants":
            raws = {v["raw"] for v in found["vendor_spellings"] if v["master"] == ref}
            hit = "vendor list" if set(k["also"]) <= raws and ref in text else None
        elif name == "July cost on the June list":
            hit = entry("cutoff", lambda e: number(e) == ref and near(e["amount"], k["amount"]))
        elif name == "Wrong department":
            hit = entry("department", lambda e: number(e) == ref and e.get("debit_department") == k["right"])
        elif name == "Invoice does not add up":
            hit = next((x["id"] for x in judge["exceptions"] if ref in json.dumps(x)), None)
        else:
            hit = None
        used.add(hit)
        hits += bool(hit)
        rows.append(f"| {name} | {ref} | {'Found' if hit else 'MISSED'} | {hit or ''} |")
    correcting = [e for e in entries.values() if e["kind"] not in ("depreciation", "prepaid")]
    false = [e["id"] for e in correcting if e["id"] not in used]
    report = [f"# Score for {month}", "", f"Found {hits} of {len(key['errors'])} planted errors. Correcting entries with no planted error behind them: {len(false)}"
              + (f" ({', '.join(false)})" if false else "") + ".", "", "| Planted error | Reference | Result | Where in the workbook |", "|---|---|---|---|", *rows, "",
              "Items that should have been left alone:", ""]
    for x in key["leave_alone"]:
        wrong = any(e["ref"] == x["ref"] for e in entries.values())
        report.append(f"- {x['item']} ({x['ref']}): {'WRONGLY BOOKED' if wrong else 'correctly not booked'}.")
    note = ROOT / "docs" / "score_note.md"
    if note.exists():
        report += ["", note.read_text().strip(), ""]
    (ROOT / "docs" / f"score_{month}.md").write_text("\n".join(report))
    print("\n".join(report))


if __name__ == "__main__":
    main(sys.argv[1])
