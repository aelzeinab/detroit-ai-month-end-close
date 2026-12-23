"""Create the SIMULATED June 2020 files and plant known errors for /close to find.

  python make_simulated.py                      one of each error, as used for June 2020
  python make_simulated.py --varied FOLDER      a harder set in a new project folder: a random number
                                                of each error, including kinds the first set lacks
Files are created once and never overwritten.

Where each error lands is chosen at random and written only to docs/answer_key.*,
so whoever runs /close does not know the answers unless they open the key.
Every vendor and the bank are invented. Nothing here is a City of Detroit document.
"""
import csv
import json
import random
import secrets
import shutil
import sys
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent.parent
INBOX = ROOT / "inbox" / "2020-06"
DPW, PARK = "Department of Public Works", "Municipal Parking"
LABEL = "SIMULATED - practice document, invented for a portfolio project"
END = date(2020, 6, 30)

CHART = [
    (1010, "Cash", "Asset"), (1310, "Prepaid expenses", "Asset"),
    (1500, "Vehicles and equipment", "Asset"), (1510, "Accumulated depreciation", "Asset"),
    (1600, "Construction in progress - streets", "Asset"),
    (2010, "Accounts payable", "Liability"), (2100, "Accrued liabilities", "Liability"),
    (3000, "Net position", "Equity"), (4000, "City funding", "Revenue"),
    (4100, "Parking revenue", "Revenue"), (5010, "Salaries and benefits", "Expense"),
    (6010, "Waste collection and disposal", "Expense"), (6020, "Road materials", "Expense"),
    (6030, "Operating and sign supplies", "Expense"), (6040, "Uniforms", "Expense"),
    (6050, "Repairs and maintenance", "Expense"), (6060, "Security services", "Expense"),
    (6070, "Contract services", "Expense"), (6080, "Utilities", "Expense"),
    (6090, "Software and IT services", "Expense"), (6100, "Telecommunications", "Expense"),
    (6110, "Small equipment", "Expense"), (6120, "Insurance", "Expense"),
    (6130, "Depreciation", "Expense"), (6140, "Bank fees", "Expense"),
    (6150, "Building operating costs", "Expense"),
]

VENDORS = {
    "BR": ("Brindlewick Fleet Parts LLC", ["BRINDLEWICK FLEET PARTS", "Brindlewick Fleet Prts LLC", "Brindle-wick Fleet Parts, L.L.C."]),
    "TA": ("Tallowmere Signs & Striping Inc", ["TALLOWMERE SIGNS AND STRIPING", "Tallowmere Sign & Striping Inc.", "Tallow Mere Signs & Striping"]),
    "QU": ("Quenby Hollow Aggregate Co", ["QUENBY HOLLOW AGGREGATE", "Quenby Hollow Aggregates Company", "Quenby Holow Aggregate Co"]),
    "FE": ("Fenwarden Facility Services LLC", ["FENWARDEN FACILITY SVCS", "Fenwarden Facilities Services LLC", "Fen Warden Facility Services"]),
    "PE": ("Pellworth Uniform Supply Co", ["PELLWORTH UNIFORM SUPPLY", "Pelworth Uniform Supply Co.", "Pellworth Uniforms Supply Company"]),
    "VA": ("Vantry Lane Software Inc", ["VANTRY LANE SOFTWARE", "Vantry Ln Software, Inc.", "VantryLane Software Inc"]),
    "CO": ("Corrowdale Engineering Group", ["CORROWDALE ENGINEERING GRP", "Corrowdale Engineering", "Corowdale Engineering Group"]),
    "MA": ("Marrowby Traffic Controls LLC", ["MARROWBY TRAFFIC CONTROLS", "Marrowby Traffic Control LLC", "Marroby Traffic Controls LLC"]),
}

# vendor, department, description, correct account, low, high
JUNE_WORK = [
    ("BR", DPW, "Brake and hydraulic repair, refuse truck 214", 6050, 2400, 9800),
    ("BR", DPW, "Preventive maintenance service, street sweepers", 6050, 1800, 7200),
    ("TA", DPW, "Reflective sign blanks and posts", 6030, 2100, 8900),
    ("TA", PARK, "Replacement parking zone signs", 6030, 900, 3900),
    ("QU", DPW, "Crushed limestone, 21AA, delivered", 6020, 5200, 19000),
    ("QU", DPW, "Cold patch asphalt mix", 6020, 4100, 16500),
    ("FE", PARK, "Janitorial service, parking garages, June 2020", 6150, 3200, 8700),
    ("FE", PARK, "Garage elevator inspection and service", 6150, 1400, 5200),
    ("PE", DPW, "Work uniforms and safety vests", 6040, 1200, 4800),
    ("VA", PARK, "Permit system hosting, June 2020", 6090, 1900, 6800),
    ("CO", DPW, "Design services, street reconstruction project", 1600, 12500, 48000),
    ("MA", DPW, "Traffic signal maintenance call-outs", 6050, 2600, 9400),
    ("MA", PARK, "Pay station keypad repairs", 6050, 1100, 5600),
]
OLDER = [
    ("BR", DPW, "Alternator and battery replacement", 6050, 47), ("BR", DPW, "Tire service, packer trucks", 6050, 72),
    ("TA", DPW, "Street name sign panels", 6030, 55), ("QU", DPW, "Concrete sand", 6020, 41),
    ("QU", DPW, "Road salt, spring top-up", 6020, 98), ("FE", PARK, "Garage window cleaning", 6150, 64),
    ("PE", PARK, "Enforcement officer jackets", 6040, 38), ("PE", DPW, "Rain gear", 6040, 110),
    ("VA", DPW, "Route planning software support", 6090, 52), ("CO", DPW, "Survey work, street reconstruction project", 1600, 83),
    ("MA", DPW, "Signal cabinet parts", 6050, 44), ("TA", PARK, "Meter decals", 6030, 126),
    ("VA", PARK, "Handheld device support", 6090, 35), ("FE", PARK, "Stairwell light repair", 6150, 58),
]
WRONG = {6050: 1500, 6030: 6040, 6020: 6050, 6150: 6090, 6040: 6030, 6090: 6050, 1600: 6070}

ASSETS = [
    ("FA-001", "Refuse truck 208", DPW, date(2016, 9, 14), 268000, 28000, 8),
    ("FA-002", "Refuse truck 214", DPW, date(2018, 3, 5), 291500, 29000, 8),
    ("FA-003", "Street sweeper 31", DPW, date(2017, 7, 20), 224000, 20000, 7),
    ("FA-004", "Asphalt roller", DPW, date(2012, 5, 11), 86000, 6000, 7),
    ("FA-005", "Sign shop router table", DPW, date(2019, 11, 25), 41200, 2000, 10),
    ("FA-006", "Garage access gates", PARK, date(2018, 10, 1), 132000, 0, 10),
    ("FA-007", "Pay stations, set of 40", PARK, date(2016, 1, 18), 318000, 18000, 7),
    ("FA-008", "Enforcement vehicle 12", PARK, date(2019, 8, 9), 28400, 4400, 5),
]
PREPAIDS = [
    ("PP-01", "Fleet insurance policy", DPW, date(2019, 7, 1), date(2020, 6, 30), 186000, 6120),
    ("PP-02", "Pavement management software licence", DPW, date(2020, 1, 1), date(2020, 12, 31), 38400, 6090),
    ("PP-03", "Garage property insurance", PARK, date(2019, 10, 1), date(2020, 9, 30), 57000, 6120),
    ("PP-04", "Parking citation software licence", PARK, date(2020, 3, 1), date(2021, 2, 28), 45600, 6090),
]


def months_between(a, b):
    """Whole months from the month of a to the month of b."""
    return (b.year - a.year) * 12 + b.month - a.month


def write_csv(name, header, rows):
    with open(INBOX / name, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(header)
        w.writerows(rows)


def budget_account(r):
    """Rough mapping used only to make a believable budget. /close does its own coding."""
    o, amount = r["object_desc"], float(r["invoice_amount"])
    table = [("Acquisitions - Veh", 1500 if amount >= 5000 else 6050), ("Acquisitions Misc", 6110),
             ("Advertising", 6100), ("Building", 6150), ("Major Rep", 1600), ("Contract Svcs-Constr", 1600),
             ("Contract Svcs-Other-Sec", 6060), ("Employee Uni", 6040), ("Hardware", 6090), ("Software", 6090),
             ("Purchased Comp", 6090), ("Pur Svcs-Tip", 6010), ("Repairs", 6050), ("Telecom", 6100),
             ("Utilities", 6080), ("Oper Supplies-Sign", 6030)]
    for prefix, account in table:
        if o.startswith(prefix):
            return account
    if o.startswith("Contract Svcs-Other-Misc"):
        return 6010 if amount > 500000 else 6070
    return 6020 if amount > 3000 and "CDW" not in r["vendor_name"] else 6030


def page_label(c):
    c.setFillColor(colors.HexColor("#B00020"))
    c.setFont("Helvetica-Bold", 9)
    c.drawCentredString(306, 770, LABEL)
    c.setFillColor(colors.black)


def invoice_pdf(path, inv, style):
    c = canvas.Canvas(str(path), pagesize=letter)
    page_label(c)
    x = 60 if style != 1 else 330
    c.setFont("Helvetica-Bold", 15)
    c.drawString(60, 730, inv["vendor"])
    c.setFont("Helvetica", 9)
    c.drawString(60, 716, "Invented vendor - not a real business")
    number, dated, service = [("Invoice No:", "Invoice Date:", "Service period:"),
                              ("Invoice #", "Date", "For work performed"),
                              ("INVOICE NUMBER", "ISSUED", "SERVICE DATES")][style]
    c.setFont("Helvetica", 11)
    when = [f"{inv['date']:%B} {inv['date'].day}, {inv['date'].year}", f"{inv['date']:%m/%d/%Y}",
            f"{inv['date']:%d-%b-%Y}"][style]
    for i, (k, v) in enumerate([(number, inv["number"]), (dated, when),
                                (service, inv["service"]), ("Terms:", "Net 30")]):
        c.drawString(x, 680 - 16 * i, f"{k} {v}")
    c.drawString(60, 600, "Bill to: Practice ledger - " + inv["dept"])
    c.line(60, 575, 550, 575)
    c.drawString(60, 560, "Description")
    c.drawRightString(550, 560, "Amount")
    c.line(60, 553, 550, 553)
    first = round(inv["amount"] * inv["split"], 2)
    shown = round(first + inv.get("math", 0), 2)  # a planted invoice whose lines do not add up
    c.drawString(60, 535, inv["desc"])
    c.drawRightString(550, 535, f"{shown:,.2f}")
    c.drawString(60, 518, "Delivery, labour and materials for the above")
    c.drawRightString(550, 518, f"{inv['amount'] - first:,.2f}")
    c.line(400, 505, 550, 505)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(400, 488, ["Total due", "TOTAL", "Amount due"][style])
    c.drawRightString(550, 488, f"${inv['amount']:,.2f}")
    c.save()


def bank_pdf(path, lines, opening):
    c = canvas.Canvas(str(path), pagesize=letter)
    balance, y, page = opening, 0, 0

    def header():
        nonlocal y, page
        page += 1
        page_label(c)
        c.setFont("Helvetica-Bold", 14)
        c.drawString(50, 740, "Practice Community Bank (invented)")
        c.setFont("Helvetica", 9)
        c.drawString(50, 726, "Account: Public Works and Parking practice account   Statement: June 1 to June 30, 2020"
                              f"   Page {page}")
        c.setFont("Helvetica-Bold", 9)
        for x, t in ((50, "Date"), (105, "Reference"), (190, "Description")):
            c.drawString(x, 704, t)
        for x, t in ((400, "Withdrawals"), (475, "Deposits"), (560, "Balance")):
            c.drawRightString(x, 704, t)
        c.line(50, 699, 560, 699)
        c.setFont("Helvetica", 9)
        y = 685

    header()
    c.drawString(190, y, "Opening balance")
    c.drawRightString(560, y, f"{balance:,.2f}")
    for d, ref, text, amount in lines:
        y -= 14
        if y < 60:
            c.showPage()
            header()
        balance = round(balance + amount, 2)
        c.drawString(50, y, f"{d:%m/%d/%Y}")
        c.drawString(105, y, ref)
        c.drawString(190, y, text)
        c.drawRightString(400 if amount < 0 else 475, y, f"{abs(amount):,.2f}")
        c.drawRightString(560, y, f"{balance:,.2f}")
    y -= 18
    c.setFont("Helvetica-Bold", 9)
    c.drawString(190, y, "Closing balance")
    c.drawRightString(560, y, f"{balance:,.2f}")
    c.save()


def swap_digits(rng, amount):
    """Swap two neighbouring, different whole-dollar digits, as a typist would."""
    whole, cents = f"{amount:.2f}".split(".")
    spots = [i for i in range(len(whole) - 1) if whole[i] != whole[i + 1] and not (i == 0 and whole[1] == "0")]
    i = rng.choice(spots)
    return float(whole[:i] + whole[i + 1] + whole[i] + whole[i + 2:] + "." + cents)


def main(varied=False):
    if (INBOX / "SIM_trial_balance.csv").exists():
        raise SystemExit("Simulated files already exist; raw files are never overwritten")
    seed = secrets.randbits(48)
    rng = random.Random(seed)
    (INBOX / "SIM_invoices").mkdir(parents=True, exist_ok=True)
    key = []

    # ---- June invoices (with PDFs) and older open invoices (list only)
    numbers = {v: rng.randint(1100, 8800) for v in VENDORS}

    def new_number(v):
        numbers[v] += rng.randint(3, 60)
        return f"{v}-0{numbers[v]}"

    june, usable = [], 0
    for v, dept, desc, acct, low, high in JUNE_WORK:
        while True:
            amount = round(rng.uniform(low, high), 2)
            whole = f"{amount:.0f}"
            if len(set(whole)) >= 3:
                break
        day = rng.randint(3, 27)
        june.append(dict(v=v, vendor=VENDORS[v][0], dept=dept, desc=desc, acct=acct, amount=amount,
                         date=date(2020, 6, day), service="June 1 to June 30, 2020" if "June 2020" in desc
                         else f"June {max(1, day - rng.randint(1, 6))}, 2020", split=rng.uniform(.55, .85)))
    older = []
    for v, dept, desc, acct, age in OLDER:
        older.append(dict(v=v, vendor=VENDORS[v][0], dept=dept, desc=desc, acct=acct,
                          amount=round(rng.uniform(450, 7600), 2), date=END - timedelta(days=age)))
    for inv in sorted(older + june, key=lambda i: i["date"]):
        inv["number"] = new_number(inv["v"])
    count = {k: rng.randint(0, 2) if varied else 1 for k in ("missing", "transposed", "miscoded", "dup")}
    count.update({k: rng.randint(0, 1) if varied else 0 for k in ("department", "math")})
    early = varied and rng.random() < .5
    picked = iter(rng.sample(june, sum(count.values())))
    plan = {k: [next(picked) for _ in range(n)] for k, n in count.items()}
    # A missing invoice arrived in July for June work.
    for i in plan["missing"]:
        i["date"] = date(2020, 7, rng.randint(2, 9))
        i["number"] = new_number(i["v"])
    for i in plan["math"]:
        i["math"] = float(rng.choice([-1, 1]) * rng.randint(60, 400))
    # A July invoice for July work: correctly absent from June. /close should leave it alone.
    cutoff = dict(v="FE", vendor=VENDORS["FE"][0], dept=PARK, desc="Janitorial service, parking garages, July 2020",
                  acct=6150, amount=round(rng.uniform(3200, 8700), 2), date=date(2020, 7, 1), number=new_number("FE"),
                  service="July 1 to July 31, 2020", split=.7)

    listed = [dict(i, as_amount=i["amount"], as_acct=i["acct"], as_vendor=i["vendor"], as_number=i["number"])
              for i in older + june + ([cutoff] if early else []) if not any(i is x for x in plan["missing"])]
    by_number = {i["number"]: i for i in listed}
    for i in plan["transposed"]:
        by_number[i["number"]]["as_amount"] = swap_digits(rng, i["amount"])
    for i in plan["miscoded"]:
        by_number[i["number"]]["as_acct"] = WRONG[i["acct"]]
    for i in plan["department"]:
        by_number[i["number"]]["dept"] = PARK if i["dept"] == DPW else DPW
    counts = defaultdict(list)
    for i in listed:
        counts[i["v"]].append(i)
    alias_v = rng.choice([v for v in counts if len(counts[v]) >= 3 and v not in [x["v"] for x in plan["dup"]]])
    variants = rng.sample(VENDORS[alias_v][1], 2)
    chosen = rng.sample(counts[alias_v], 2)
    for i, name in zip(chosen, variants):
        i["as_vendor"] = name
    copies = {}
    for i in plan["dup"]:
        original = by_number[i["number"]]
        copies[i["number"]] = rng.choice([i["number"].replace("-0", "-"), i["number"].replace("-", "")])
        listed.append(dict(original, as_number=copies[i["number"]]))
    rng.shuffle(listed)
    rows = []
    for i in listed:
        due = i["date"] + timedelta(days=30)
        f = rng.choice(["%Y-%m-%d", "%m/%d/%Y", "%d-%b-%y"])
        money = rng.choice(["{:.2f}", "${:,.2f}", "{:,.2f}"]).format(i["as_amount"])
        pad = rng.choice(["", "", " ", "  "])
        rows.append([pad + i["as_vendor"] + pad, i["as_number"], i["date"].strftime(f), due.strftime(f), money,
                     i["dept"], i["as_acct"], i["desc"]])
    write_csv("SIM_ap_open_invoices.csv", ["vendor", "invoice_number", "invoice_date", "due_date", "amount",
                                           "department", "gl_account", "description"], rows)
    pdfs = june + [cutoff]
    rng.shuffle(pdfs)
    for n, inv in enumerate(pdfs, 1):
        invoice_pdf(INBOX / "SIM_invoices" / f"SIM_invoice_{n:02}.pdf", inv, n % 3)
        inv["file"] = f"SIM_invoice_{n:02}.pdf"

    listing = "SIM_ap_open_invoices.csv"
    key += [dict(error="Duplicate invoice", where=listing, ref=i["number"], also=copies[i["number"]], amount=i["amount"],
                 fix="Remove the second entry") for i in plan["dup"]]
    key += [dict(error="Transposed amount", where=listing, ref=i["number"], wrong=by_number[i["number"]]["as_amount"],
                 right=i["amount"], fix="Correct to the invoice PDF") for i in plan["transposed"]]
    key += [dict(error="Miscoded expense", where=listing, ref=i["number"], wrong=WRONG[i["acct"]], right=i["acct"],
                 fix="Reclassify") for i in plan["miscoded"]]
    key += [dict(error="Missing accrual", where=i["file"], ref=i["number"], amount=i["amount"], right=i["acct"],
                 fix="Accrue to June: June work, invoiced in July, not on the list") for i in plan["missing"]]
    key += [dict(error="Wrong department", where=listing, ref=i["number"], right=i["dept"], amount=i["amount"],
                 fix="Move to the department on the invoice PDF") for i in plan["department"]]
    key += [dict(error="Invoice does not add up", where=i["file"], ref=i["number"], amount=i["math"],
                 fix="Question the invoice; its lines do not equal its total") for i in plan["math"]]
    if early:
        key.append(dict(error="July cost on the June list", where=listing, ref=cutoff["number"], amount=cutoff["amount"], right=cutoff["acct"],
                        fix="Remove from June"))
    key.append(dict(error="Vendor name variants", where=listing, ref=VENDORS[alias_v][0], also=variants, fix="Map to one vendor"))

    # ---- cash book items other than vendor payments
    other = [(date(2020, 6, 2), "TRF-0602", "City funding transfer", DPW, 4000, 7600000.00),
             (date(2020, 6, 12), "PAY-0612", "Payroll", DPW, 5010, -412350.18), (date(2020, 6, 12), "PAY-0612P", "Payroll", PARK, 5010, -96240.55),
             (date(2020, 6, 26), "PAY-0626", "Payroll", DPW, 5010, -409118.74), (date(2020, 6, 26), "PAY-0626P", "Payroll", PARK, 5010, -95872.31)]
    for d in (5, 12, 19, 26, 30):
        other.append((date(2020, 6, d), f"DEP-06{d:02}", "Parking receipts", PARK, 4100, round(rng.uniform(21000, 68000), 2)))
    write_csv("SIM_other_cash_activity.csv", ["date", "reference", "description", "department", "gl_account", "amount"],
              [[f"{d:%Y-%m-%d}", *rest] for d, *rest in other])

    # ---- bank statement
    real = list(csv.DictReader(open(INBOX / "REAL_detroit_open_checkbook.csv", encoding="utf-8")))
    checks = defaultdict(float)
    paid_on = {}
    for r in real:
        day, month, year = map(int, r["accounting_date"].split("/"))
        checks[r["check_number"]] += float(r["invoice_payment_dist_amount"])
        paid_on[r["check_number"]] = date(year, month, day)
    late = [c for c in checks if paid_on[c].day >= 19 and 500 < checks[c] < 60000]
    outstanding = rng.sample(sorted(late), rng.randint(1, 3))
    lines = []
    for ref, amount in checks.items():
        if ref not in outstanding:
            cleared = min(paid_on[ref] + timedelta(days=rng.randint(2, 7)), END)
            lines.append((cleared, "CHK " + ref, "Check paid", -round(amount, 2)))
    for d, ref, text, _, _, amount in other:
        if ref != "DEP-0630":  # banked on July 1: a normal deposit in transit
            lines.append((d + timedelta(days=0 if amount < 0 else rng.randint(0, 1)), ref, text, amount))
    fee = round(rng.uniform(38, 210), 2)
    lines.append((END, "FEE-0630", "Monthly account service fee", -fee))
    lines.sort(key=lambda x: (x[0], x[1]))
    opening = 2418650.00
    bank_pdf(INBOX / "SIM_bank_statement.pdf", lines, opening)
    key += [dict(error="Outstanding check", where="SIM_bank_statement.pdf", ref=c, amount=round(checks[c], 2),
                 fix="Reconciling item, no entry") for c in outstanding]
    key.append(dict(error="Unrecorded bank fee", where="SIM_bank_statement.pdf", ref="FEE-0630", amount=fee, fix="Record the fee"))

    # ---- fixed assets and prepaids
    write_csv("SIM_fixed_assets.csv", ["asset_id", "description", "department", "in_service", "cost", "salvage", "life_years"],
              [[a, b, c, f"{d:%Y-%m-%d}", e, f, g] for a, b, c, d, e, f, g in ASSETS])
    write_csv("SIM_prepaids.csv", ["prepaid_id", "description", "department", "start", "end", "amount", "gl_account"],
              [[a, b, c, f"{d:%Y-%m-%d}", f"{e:%Y-%m-%d}", f, g] for a, b, c, d, e, f, g in PREPAIDS])
    accumulated = 0
    may = date(2020, 5, 31)
    for *_, start, cost, salvage, life in ASSETS:
        monthly = round((cost - salvage) / (life * 12), 2)
        accumulated += min(monthly * months_between(start, may), cost - salvage)
    unexpired = 0
    for _, _, _, start, end, amount, _ in PREPAIDS:
        n = months_between(start, end) + 1
        unexpired += amount - round(amount / n, 2) * (months_between(start, may) + 1)

    # ---- opening balances at May 31 (June vendor payments and open invoices are posted by /close)
    ytd = {5010: 10912400.25, 6010: 21480300.10, 6020: 1204410.77, 6030: 212480.31, 6040: 96120.44, 6050: 388210.90,
           6060: 171340.05, 6070: 402118.36, 6080: 712905.62, 6090: 298440.18, 6100: 24610.72, 6110: 61240.00,
           6120: 208500.00, 6130: 118640.00, 6140: 1290.45, 6150: 690320.55}
    bal = {1010: opening, 1310: round(unexpired, 2), 1500: float(sum(a[4] for a in ASSETS)),
           1510: -round(accumulated, 2), 1600: 18240600.00, 2010: 0.0, 2100: 0.0,
           4000: -54500000.00, 4100: -2350210.88, **ytd}
    bal[3000] = -round(sum(bal.values()), 2)
    write_csv("SIM_trial_balance.csv", ["gl_account", "account_name", "type", "balance_2020_05_31"],
              [[a, n, t_, f"{bal[a]:.2f}"] for a, n, t_ in CHART])

    # ---- June budget
    spend = defaultdict(float)
    for r in real:
        spend[(r["agency_desc"], budget_account(r))] += float(r["invoice_payment_dist_amount"])
    for i in older + june:
        spend[(i["dept"], i["acct"])] += i["amount"]
    for _, _, _, dept, acct, amount in other:
        if acct == 5010:
            spend[(dept, acct)] -= amount
    for _, _, dept, start, cost, salvage, life in ASSETS:
        if months_between(start, may) < life * 12:
            spend[(dept, 6130)] += (cost - salvage) / (life * 12)
    for _, _, dept, start, end, amount, acct in PREPAIDS:
        spend[(dept, acct)] += amount / (months_between(start, end) + 1)
    spend[(DPW, 6140)] += 100
    write_csv("SIM_budget.csv", ["department", "gl_account", "june_2020_budget"],
              [[d, a, max(100, round(abs(v) * rng.choice([.78, .9, .95, .98, 1.02, 1.05, 1.12, 1.3]), -2))]
               for (d, a), v in sorted(spend.items())])

    # ---- answer key
    (ROOT / "docs" / "answer_key.json").write_text(json.dumps({"seed": seed, "errors": key, "leave_alone": [
        *([] if early else [dict(item="July invoice for July work", where=cutoff["file"], ref=cutoff["number"])]),
        dict(item="Deposit in transit", ref="DEP-0630")]}, indent=2, default=str))
    text = ["# Answer key: planted errors (SIMULATED data)", "",
            "`/close` must not read this file. It is used only by `scripts/score.py` after a run.", "",
            "| # | Error | Where | Reference | Details | Correct treatment |", "|---|---|---|---|---|---|"]
    for n, k in enumerate(key, 1):
        details = ", ".join(f"{a}: {b}" for a, b in k.items() if a in ("also", "wrong", "right", "amount"))
        text.append(f"| {n} | {k['error']} | {k['where']} | {k['ref']} | {details} | {k['fix']} |")
    text += ["", "Not errors, and `/close` should not book them:", "",
             *([] if early else [f"- {cutoff['file']} ({cutoff['number']}): a July invoice for July work."]),
             "- DEP-0630: parking receipts banked on July 1, a normal deposit in transit."]
    (ROOT / "docs" / "answer_key.md").write_text("\n".join(text) + "\n")
    print("Simulated files created. The planted errors are listed only in docs/answer_key.md.")


if __name__ == "__main__":
    if sys.argv[1:2] == ["--varied"] and len(sys.argv) == 3:
        real_file = INBOX / "REAL_detroit_open_checkbook.csv"
        ROOT = Path(sys.argv[2]).resolve()
        INBOX = ROOT / "inbox" / "2020-06"
        for folder in (INBOX, ROOT / "docs"):
            folder.mkdir(parents=True)
        shutil.copy(real_file, INBOX)
        main(varied=True)
    elif len(sys.argv) == 1:
        main()
    else:
        raise SystemExit(__doc__)
