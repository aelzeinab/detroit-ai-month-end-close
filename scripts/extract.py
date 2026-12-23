"""Step 1-2 of /close: read every raw file, clean it, and keep a source reference for each line.

  python scripts/extract.py 2020-06

Reads inbox/<month>, writes work/<month>/*.csv. Raw files are opened read-only.
Every change of substance to a value is written to cleaning_log.csv.
"""
import csv
import hashlib
import json
import re
import sys
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

import pdfplumber

ROOT = Path(__file__).resolve().parent.parent
LOG = []
SUFFIX = {"LLC", "INC", "CO", "COMPANY", "CORP", "CORPORATION", "LTD", "LC", "L", "C", "PC", "OF", "THE"}


def read(path):
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return [dict(r, source_file=path.name, source_row=n) for n, r in enumerate(csv.DictReader(fh), 2)]


def write(folder, name, rows):
    with open(folder / name, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0]) if rows else ["empty"])
        w.writeheader()
        w.writerows(rows)


def log(row, field, raw, clean, why):
    LOG.append(dict(source_file=row["source_file"], source_row=row["source_row"], field=field,
                    raw=raw, clean=clean, why=why))


def to_date(text, order="mdy"):
    """Turn text into YYYY-MM-DD. `order` settles 04/05/2020-style dates and is chosen per file."""
    text = re.sub(r"\s+", " ", str(text).strip())
    slash = "%d/%m/%Y" if order == "dmy" else "%m/%d/%Y"
    short = "%d/%m/%y" if order == "dmy" else "%m/%d/%y"
    for f in ("%Y-%m-%d", "%Y/%m/%d", slash, short, "%d-%b-%y", "%d-%b-%Y", "%B %d, %Y"):
        try:
            return datetime.strptime(text, f).strftime("%Y-%m-%d")
        except ValueError:
            pass
    raise ValueError(f"Unreadable date: {text!r}")


def to_amount(text):
    return round(float(re.sub(r"[$,\s]", "", str(text))), 2)


def squash(name):
    words = re.sub(r"[^A-Z0-9 ]", "", name.upper().replace("&", " AND ").replace("-", "").replace(".", "")).split()
    return " ".join(w for w in words if w not in SUFFIX)


def vendor_master(names):
    """Group spellings of one vendor. Returns raw name -> (master name, similarity)."""
    master, out = [], {}
    clean = {n: re.sub(r"\s+", " ", n).strip() for n in names}
    tally = {}
    for n in names:
        tally[clean[n]] = tally.get(clean[n], 0) + 1
    for name in sorted(tally, key=lambda n: (-tally[n], n)):
        key = squash(name)
        best = max(((SequenceMatcher(None, key.replace(" ", ""), squash(m).replace(" ", "")).ratio(), m)
                    for m in master), default=(0, None))
        if best[0] >= 0.88:
            out[name] = (best[1], round(best[0], 3))
        else:
            master.append(name)
            out[name] = (name, 1.0)
    return {n: out[clean[n]] for n in names}


def payments(path):
    rows = []
    for r in read(path):
        out = dict(line_id=f"PAY-{r['ObjectId']}", vendor=re.sub(r"\s+", " ", r["vendor_name"]).strip(),
                   invoice_number=r["invoice_number"].strip(),
                   invoice_date=to_date(r["invoice_date"], "dmy"), paid_date=to_date(r["accounting_date"], "dmy"),
                   check_number=r["check_number"], department=r["agency_desc"], cost_center=r["costcenter_desc"],
                   fund=r["fund_desc"], city_object=r["object_desc"],
                   amount=to_amount(r["invoice_payment_dist_amount"]), invoice_total=to_amount(r["invoice_amount"]),
                   status=r["status_code"], source_file=r["source_file"], source_row=r["source_row"])
        if out["vendor"] != r["vendor_name"]:
            log(r, "vendor_name", r["vendor_name"], out["vendor"], "Extra spaces removed")
        rows.append(out)
    LOG.append(dict(source_file=path.name, source_row="all", field="accounting_date", raw="26/6/2020",
                    clean="2020-06-26", why="Text dates are day/month/year; parts above 12 always come first"))
    LOG.append(dict(source_file=path.name, source_row="all", field="period_name", raw="2020-06-20", clean="(not used)",
                    why="The source stored 'Jun-20' as 20 June 2020, so this column is not a real date"))
    return rows


def open_invoices(path):
    raw = read(path)
    names = vendor_master([r["vendor"] for r in raw])
    rows = []
    for n, r in enumerate(raw, 1):
        master, score = names[r["vendor"]]
        inv, due = to_date(r["invoice_date"]), to_date(r["due_date"])
        gap = (datetime.fromisoformat(due) - datetime.fromisoformat(inv)).days
        if gap != 30:
            raise SystemExit(f"{path.name} row {r['source_row']}: {gap} days between invoice and due date; check date order")
        trimmed = re.sub(r"\s+", " ", r["vendor"]).strip()
        if trimmed != master:
            log(r, "vendor", trimmed, master, f"Likely the same vendor (similarity {score})")
        rows.append(dict(line_id=f"OPN-{n:03}", vendor=master, vendor_raw=trimmed, vendor_score=score,
                         invoice_number=r["invoice_number"].strip(), invoice_date=inv, due_date=due,
                         amount=to_amount(r["amount"]), department=r["department"], recorded_account=int(r["gl_account"]),
                         description=r["description"], source_file=r["source_file"], source_row=r["source_row"]))
    LOG.append(dict(source_file=path.name, source_row="all", field="invoice_date, due_date, amount", raw="three date styles, $ and commas",
                    clean="YYYY-MM-DD, plain numbers", why="Slash dates read as month/day; every due date is then exactly 30 days later"))
    return rows


def find(pattern, text, what, name):
    m = re.search(pattern, text, re.I | re.M)
    if not m:
        raise SystemExit(f"{name}: could not read the {what}; read this page by eye and add it by hand")
    return m.group(1).strip()


def invoice_pdfs(folder):
    rows = []
    for path in sorted(folder.glob("*.pdf")):
        with pdfplumber.open(path) as pdf:
            text = "\n".join(p.extract_text() or "" for p in pdf.pages)
            pages = len(pdf.pages)
        lines = text.splitlines()
        total = to_amount(find(r"^(?:Total due|TOTAL|Amount due)\s+(\$[\d,]+\.\d\d)", text, "total", path.name))
        start = next(i for i, l in enumerate(lines) if l.startswith("Description"))
        items = [re.match(r"(.+?)\s+([\d,]+\.\d\d)$", l) for l in lines[start + 1:]]
        items = [(m[1], to_amount(m[2])) for m in items if m and "$" not in m[0]]
        rows.append(dict(vendor=lines[1].strip(),
                         invoice_number=find(r"(?:Invoice No:|Invoice #|INVOICE NUMBER)\s+(\S+)", text, "invoice number", path.name),
                         invoice_date=to_date(find(r"(?:Invoice Date:|^Date|ISSUED)\s+(.+)$", text, "date", path.name)),
                         service=find(r"(?:Service period:|For work performed|SERVICE DATES)\s+(.+)$", text, "service period", path.name),
                         department=find(r"Bill to: Practice ledger - (.+)$", text, "department", path.name),
                         description=items[0][0], amount=total, lines_add_up=abs(sum(a for _, a in items) - total) < .005,
                         source_file=path.name, source_row=f"page 1 of {pages}"))
    return rows


def bank_statement(path):
    rows, opening, closing, balance = [], None, None, None
    with pdfplumber.open(path) as pdf:
        for n, page in enumerate(pdf.pages, 1):
            for line in (page.extract_text() or "").splitlines():
                m = re.match(r"(\d\d/\d\d/\d{4}) (.+?) ([\d,]+\.\d\d) (-?[\d,]+\.\d\d)$", line)
                if m:
                    after = to_amount(m[4])
                    amount = round(after - balance, 2)
                    if abs(abs(amount) - to_amount(m[3])) > .005:
                        raise SystemExit(f"{path.name} page {n}: running balance does not follow: {line}")
                    ref = re.match(r"CHK \d+|\S+", m[2])[0]
                    rows.append(dict(date=to_date(m[1]), reference=ref.replace("CHK ", ""),
                                     description=m[2][len(ref):].strip(), amount=amount, source_file=path.name,
                                     source_row=f"page {n}, line {len(rows) + 1}"))
                    balance = after
                elif line.startswith("Opening balance"):
                    opening = balance = to_amount(line.split()[-1])
                elif line.startswith("Closing balance"):
                    closing = to_amount(line.split()[-1])
    if closing is None or abs(closing - balance) > .005:
        raise SystemExit("Bank statement: closing balance does not follow from the lines read")
    return rows, opening, closing


def main(month):
    inbox, work = ROOT / "inbox" / month, ROOT / "work" / month
    work.mkdir(parents=True, exist_ok=True)
    pays = payments(inbox / "REAL_detroit_open_checkbook.csv")
    write(work, "payments.csv", pays)
    write(work, "open_invoices.csv", open_invoices(inbox / "SIM_ap_open_invoices.csv"))
    write(work, "invoice_pdfs.csv", invoice_pdfs(inbox / "SIM_invoices"))
    bank, opening, closing = bank_statement(inbox / "SIM_bank_statement.pdf")
    write(work, "bank.csv", bank)
    for name in ("other_cash_activity", "trial_balance", "budget", "fixed_assets", "prepaids"):
        write(work, name + ".csv", read(inbox / f"SIM_{name}.csv"))
    write(work, "cleaning_log.csv", LOG)
    files = sorted(p for p in inbox.rglob("*") if p.is_file())
    (work / "source.json").write_text(json.dumps({
        "month": month, "bank_opening": opening, "bank_closing": closing,
        "payment_lines": len(pays), "payment_total": round(sum(p["amount"] for p in pays), 2),
        "sha256": {str(p.relative_to(inbox)): hashlib.sha256(p.read_bytes()).hexdigest() for p in files}}, indent=2))
    print(f"{len(pays)} payment lines, {len(bank)} bank lines, {len(files)} raw files read, {len(LOG)} cleaning notes")


if __name__ == "__main__":
    main(sys.argv[1])
