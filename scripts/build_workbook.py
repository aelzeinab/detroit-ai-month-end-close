"""Step 4 of /close: write output/<month>_close.xlsx from the cleaned files and Claude's judgments.

  python scripts/build_workbook.py 2020-06

Every total, match and variance in the workbook is a live Excel formula.
The workbook is built twice: LibreOffice calculates a test copy (with INDEX/MATCH in place
of XLOOKUP, which it lacks), and those results are stored beside the formulas in the final
file so that previews show numbers. Excel recalculates everything when the file opens.
"""
import csv
import fnmatch
import json
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from datetime import date
from pathlib import Path

import openpyxl
import xlsxwriter
import xlsxwriter.worksheet

# xlsxwriter would store XLOOKUP as a spilling array formula, which Excel does not allow inside
# tables. Every lookup here returns one value, so store them as ordinary formulas.
xlsxwriter.worksheet.re_dynamic_function = re.compile(r"(?!)")

ROOT = Path(__file__).resolve().parent.parent
DPW, PARK = "Department of Public Works", "Municipal Parking"
REAL = "REAL DATA: City of Detroit Open Checkbook. Public, unaudited and historical."
SIM = "SIMULATED DATA: invented for this project. Not City records."
MIXED = "MIXED: vendor payments are real City of Detroit data (unaudited, historical). Everything else is simulated."
MONEY, WHOLE, DAY, PCT = '#,##0.00;(#,##0.00);"-"', '#,##0;(#,##0);"-"', "yyyy-mm-dd", "0.0%"
NAVY, BAND, INPUT_FILL, GREY = "#1F3A5F", "#EAF0F7", "#FFF9DB", "#666666"


def load(folder, name):
    with open(folder / name, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def num(text):
    value = float(text)
    return int(value) if value.is_integer() else value


def matches(pattern, value):
    return fnmatch.fnmatch(value.lower(), pattern.lower())


class Book:
    """Thin layer over xlsxwriter: house style, table formulas and stored results."""

    def __init__(self, path, xlookup=True, results=None):
        self.wb = xlsxwriter.Workbook(str(path))
        self.wb.set_calc_mode("auto")
        self.wb.formats[0].set_font_name("Arial")
        self.wb.formats[0].set_font_size(10)
        self.xlookup, self.results, self.cache, self.home = xlookup, results or {}, {}, {}

    def fmt(self, **kw):
        kw = {"font_name": "Arial", "font_size": 10, "valign": "top", **kw}
        k = tuple(sorted(kw.items()))
        if k not in self.cache:
            self.cache[k] = self.wb.add_format(kw)
        return self.cache[k]

    def sheet(self, name, label, how, widths):
        ws = self.wb.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.write(0, 0, name, self.fmt(bold=True, font_size=16, font_color=NAVY))
        color = "#8A4B00" if "SIMULATED" in label or "MIXED" in label else "#1B5E20"
        ws.write(1, 0, label, self.fmt(bold=True, font_color=color))
        ws.write(2, 0, how, self.fmt(font_color=GREY))
        for i, w in enumerate(widths):
            ws.set_column(i, i, w, self.fmt())
        ws.set_landscape()
        ws.fit_to_pages(1, 0)
        ws.set_paper(1)
        return ws

    def lookup(self, what, where, give, missing):
        if self.xlookup:
            return f"_xlfn.XLOOKUP({what},{where},{give},{missing})"
        return f"IFERROR(INDEX({give},MATCH({what},{where},0)),{missing})"

    def put(self, ws, r, c, value, style=None, table=None, **kw):
        """Write one cell. Blue = typed input, black = formula, green = formula that reads another tab."""
        kw = dict(kw)
        if style:
            kw["num_format"] = style
        elif isinstance(value, str) and "align" not in kw and c > 0:
            kw["indent"] = 1
        if isinstance(value, str) and value.startswith("="):
            f = value
            if table:
                f = re.sub(r"\[@\[([^\]]+)\]\]", rf"{table}[[#This Row],[\1]]", f)
                f = re.sub(r"\[@([^\]]+)\]", rf"{table}[[#This Row],[\1]]", f)
            away = any(s != ws.name for t, s in self.home.items() if t + "[" in f) or "!" in f \
                or re.search(r"ApprovalLimit|VarPct|VarAmt|CloseDate", f) and ws.name != "Summary"
            kw.setdefault("font_color", "#008000" if away else "#000000")
            ws.write_formula(r, c, f, self.fmt(**kw), self.results[(ws.name, r, c)] if (ws.name, r, c) in self.results else ("" if self.results else 0))
        elif isinstance(value, date):
            kw.setdefault("num_format", DAY)
            ws.write_datetime(r, c, value, self.fmt(font_color="#0000FF", **kw))
        elif isinstance(value, (int, float)):
            kw.setdefault("font_color", "#0000FF")
            ws.write_number(r, c, value, self.fmt(**kw))
        elif value in (None, ""):
            ws.write_blank(r, c, None, self.fmt(**kw))
        else:
            ws.write_string(r, c, str(value), self.fmt(**kw))

    def table(self, ws, name, top, left, columns, rows, wrap=()):
        """columns: (header, number format or None). Returns the last row used."""
        self.home[name] = ws.name
        last = top + len(rows)
        ws.add_table(top, left, last, left + len(columns) - 1, {
            "name": name, "style": "Table Style Light 1", "banded_rows": False,
            "columns": [{"header": h, "header_format": self.fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, valign="vcenter",
                                                                       **({"align": "right"} if f else {"indent": 1} if i else {}))}
                        for i, (h, f) in enumerate(columns)]})
        for i, row in enumerate(rows):
            for j, value in enumerate(row):
                kw = {"text_wrap": True} if columns[j][0] in wrap else {}
                if columns[j][0] in ("Decision", "Override value", "Reviewer", "Review date"):
                    kw["bg_color"] = INPUT_FILL
                    kw["font_color"] = "#0000FF"
                self.put(ws, top + 1 + i, left + j, value, columns[j][1], name, **kw)
        return last

    def heads(self, ws, r, c, names, text=()):
        """Header row over plain cells. Columns listed in `text` align left, the rest right."""
        for i, n in enumerate(names):
            ws.write(r, c + i, n, self.fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, valign="vcenter",
                                           **(({"indent": 1} if i else {}) if i in text or i == 0 else {"align": "right"})))

    def section(self, ws, r, c, text):
        ws.write(r, c, text, self.fmt(bold=True, font_size=12, font_color=NAVY))

    def flag(self, ws, area, words, bad=True):
        colors = dict(bg_color="#FBE3E1", font_color="#9C1C12") if bad else dict(bg_color="#E3F2E6", font_color="#1B5E20")
        first = area.split(":")[0]
        for w in words:
            ws.conditional_format(area, {"type": "formula", "criteria": f'=ISNUMBER(SEARCH("{w}",{first}))', "format": self.wb.add_format(colors)})


def d(text):
    return date.fromisoformat(text)


def build(path, month, xlookup, results):
    work = ROOT / "work" / month
    pays, opens, pdfs, bank, cash, tb, budget, assets, prepaid = (load(work, f + ".csv") for f in (
        "payments", "open_invoices", "invoice_pdfs", "bank", "other_cash_activity", "trial_balance", "budget", "fixed_assets", "prepaids"))
    findings = json.loads((work / "findings.json").read_text())
    judge = json.loads((work / "judgment.json").read_text())
    control = json.loads((work / "source.json").read_text())
    year, mon = map(int, month.split("-"))
    close = date(year + (mon == 12), mon % 12 + 1, 1).toordinal() - 1
    close = date.fromordinal(close)
    label = f"{close:%B %Y}"
    names = {int(a["gl_account"]): a["account_name"] for a in tb}
    kinds = {int(a["gl_account"]): a["type"] for a in tb}
    b = Book(path, xlookup, results)
    L = b.lookup

    # ---------- group payment lines for coding
    groups = {}
    for p in pays:
        size = "5000+" if float(p["invoice_total"]) >= 5000 else "<5000"
        k = (p["vendor"], p["city_object"], p["cost_center"], size)
        rule = next((x for x in judge["coding"] if matches(x["vendor"], k[0]) and matches(x["city_object"], k[1])
                     and matches(x["cost_center"], k[2]) and matches(x["invoice_size"], k[3])), None)
        if rule is None:
            raise SystemExit(f"No coding judgment for {k}")
        g = groups.setdefault(k, dict(rule=rule, lines=[]))
        g["lines"].append(p)
    rank = {"Low": 0, "Medium": 1, "High": 2}
    ordered = sorted(groups.items(), key=lambda kv: (rank[kv[1]["rule"]["confidence"]], -abs(sum(float(x["amount"]) for x in kv[1]["lines"]))))
    for n, (_, g) in enumerate(ordered, 1):
        g["id"] = f"C-{n:03}"
    by_line = {o["line_id"]: o for o in opens}
    extra_of = {x["extra"]: x["keep"] for x in findings["duplicate_open_invoice"]}
    entries, exceptions = judge["journal_entries"], judge["exceptions"]

    ws_sum = b.sheet("Summary", MIXED, "Start here. Blue cells are settings you may change. Work through the AI Review Log next.",
                     [46, 20, 20, 20, 24, 3, 40, 17, 17])
    ws_log = b.sheet("AI Review Log", MIXED, "Fill in the yellow columns: Decision, Override value (an account number for coding, a dollar amount for entries), Reviewer, Review date.",
                     [9, 15, 40, 34, 13, 13, 13, 31, 11, 58, 10, 12, 12, 13, 14, 12, 16])
    ws_ap = b.sheet("AP Data", REAL, "One row per City payment line. Final account comes from the AI Review Log, so an override there changes this tab.",
                    [13, 36, 22, 11, 11, 10, 26, 30, 28, 14, 9, 9, 28, 14, 34, 9])
    ws_va = b.sheet("Vendors and Accounts", MIXED, "Vendor list and chart of accounts. The lookup box shows XLOOKUP with a not-found message.",
                    [44, 12, 16, 10, 11, 34, 3, 10, 34, 12, 16])
    ws_bank = b.sheet("Bank Rec", SIM + " Check amounts come from the real payment lines; the bank and its statement are invented.",
                      "Book items on the left, bank statement on the right. Checks shared with other City departments show only these two departments' share.",
                      [18, 16, 12, 42, 16, 27, 14, 20, 3, 12, 14, 28, 16, 18, 14, 3, 12, 14, 24, 26, 10, 16])
    ws_je = b.sheet("Journal Entries", SIM, "Claude proposes and a person approves in the AI Review Log. Only approved entries are posted to the adjusted trial balance.",
                    [9, 28, 10, 32, 15, 15, 48, 40, 14, 16, 14, 9, 9])
    ws_fa = b.sheet("Fixed Assets and Prepaids", SIM + " Additions come from the real payment lines.",
                    "Straight-line depreciation starts the month after an asset goes into service.",
                    [12, 34, 26, 12, 14, 13, 12, 13, 13, 13, 15, 15, 13, 14])
    ws_age = b.sheet("AP Aging and Spend", MIXED, "Open invoices and aging are simulated. Spend is real City data.",
                     [32, 34, 14, 13, 15, 15, 26, 40, 10, 10, 14, 13, 14, 13, 13, 11, 12, 9])
    ws_bva = b.sheet("Budget vs Actual", MIXED, "Actual = real payments + simulated open invoices, payroll and proposed entries (unless rejected). Budgets are simulated.",
                     [27, 10, 34, 15, 15, 15, 11, 12, 70, 16, 16])
    ws_tb = b.sheet("Trial Balance", MIXED, "Debits are positive and credits are negative. June activity is posted by formula from the other tabs.",
                    [10, 34, 11, 17, 16, 17, 16, 17, 15, 15, 17, 19])
    ws_do = b.sheet("Checklist", MIXED, "Set each status as you go. The preparer and the reviewer must be different.",
                    [6, 58, 20, 16, 20, 14, 40])

    b.home.update(tblLog="AI Review Log", tblAP="AP Data", tblVendors="Vendors and Accounts", tblChart="Vendors and Accounts",
                  tblBook="Bank Rec", tblBank="Bank Rec", tblCash="Bank Rec", tblJE="Journal Entries", tblFA="Fixed Assets and Prepaids",
                  tblPP="Fixed Assets and Prepaids", tblOpen="AP Aging and Spend", tblPDF="AP Aging and Spend", tblBVA="Budget vs Actual", tblTasks="Checklist")
    for n, cell in (("CloseDate", "$B$6"), ("ApprovalLimit", "$B$7"), ("VarPct", "$B$8"), ("VarAmt", "$B$9")):
        b.wb.define_name(n, f"=Summary!{cell}")

    # ---------- AI Review Log
    suggestion = {}
    for e in entries:
        k = e["kind"]
        if k == "duplicate":
            f = f'={L(chr(34) + e["ref"] + chr(34), "tblOpen[Line ID]", "tblOpen[Recorded amount]", "0")}'
        elif k == "amount":
            q = f'"{e["ref"]}"'
            f = f'=ABS({L(q, "tblOpen[Line ID]", "tblOpen[PDF amount]", "0")}-{L(q, "tblOpen[Line ID]", "tblOpen[Recorded amount]", "0")})'
        elif k in ("reclass", "cutoff", "department"):
            f = f'={L(chr(34) + e["ref"] + chr(34), "tblOpen[Line ID]", "tblOpen[Recorded amount]" if k == "cutoff" else "tblOpen[Supported amount]", "0")}'
        elif k == "accrual":
            f = f'={L(chr(34) + e["ref"] + chr(34), "tblPDF[Invoice number]", "tblPDF[PDF amount]", "0")}'
        elif k == "bank":
            f = f'=-{L(chr(34) + e["ref"] + chr(34), "tblBank[Reference]", "tblBank[Amount]", "0")}'
        elif k == "depreciation":
            f = f'=SUMIFS(tblFA[June depreciation],tblFA[Department],"{e["ref"]}")'
        elif k == "prepaid":
            f = f'={L(chr(34) + e["ref"] + chr(34), "tblPP[Prepaid ID]", "tblPP[June expense]", "0")}'
        suggestion[e["id"]] = f
    final = '=IF([@[Override value]]<>"",[@[Override value]],[@[AI suggestion]])'
    needs = '=IF(OR([@Type]<>"Coding",[@Confidence]="Low",[@[Largest line]]>=ApprovalLimit),"Yes","No")'
    status = ('=IF([@Decision]="",IF([@[Needs approval]]="Yes","Waiting","Accepted by rule"),'
              'IF(AND([@Type]="Coding",[@Decision]<>"Approve",[@[Override value]]=""),"Enter override",'
              'IF(AND([@Type]="Journal entry",[@Decision]="Override",[@[Override value]]=""),"Enter override",'
              'IF(AND([@Decision]<>"Override",[@[Override value]]<>"",[@Type]<>"Exception"),"Choose Override",'
              'IF([@Reviewer]="","Add reviewer",IF([@[Review date]]="","Add date",[@Decision]))))))')
    blank = ["", "", "", ""]
    rows = []
    for e in entries:
        rows.append([e["id"], "Journal entry", e["title"], e["source"], suggestion[e["id"]], "=[@Amount]", suggestion[e["id"]],
                     f"Dr {e['debit']} {names[e['debit']]} / Cr {e['credit']} {names[e['credit']]}", e["confidence"], e["reason"], needs,
                     "", "", final, "", "", status])
    for e in exceptions:
        rows.append([e["id"], "Exception", e["title"], e["source"], e["amount"], "=ABS([@Amount])", "", e["suggestion"], e["confidence"],
                     e["reason"], needs, "", "", "", "", "", status])
    for (vendor, obj, cc, _), g in ordered:
        amounts = [float(x["amount"]) for x in g["lines"]]
        at = sorted(int(x["source_row"]) for x in g["lines"])
        shown = ", ".join(map(str, at[:4])) + (f" and {len(at) - 4} more" if len(at) > 4 else "")
        rows.append([g["id"], "Coding", f"{vendor}: {obj} ({cc})", f"REAL_detroit_open_checkbook.csv, row{'s' if len(at) > 1 else ''} {shown}",
                     f'=SUMIFS(tblAP[Amount],tblAP[Coding group],"{g["id"]}")', max(map(abs, amounts)), g["rule"]["account"],
                     f"={L('[@[Final value]]', 'tblChart[Account]', 'tblChart[Account name]', chr(34) + 'Not in chart' + chr(34))}",
                     g["rule"]["confidence"], g["rule"]["reason"], needs, "", "", final, "", "", status])
    cols = [("ID", None), ("Type", None), ("Item", None), ("Source", None), ("Amount", MONEY), ("Largest line", MONEY), ("AI suggestion", "General"),
            ("Meaning", None), ("Confidence", None), ("Reason", None), ("Needs approval", None), ("Decision", None), ("Override value", "General"),
            ("Final value", "General"), ("Reviewer", None), ("Review date", DAY), ("Status", None)]
    end = b.table(ws_log, "tblLog", 4, 0, cols, rows, wrap=("Item", "Source", "Meaning", "Reason"))
    for i, row in enumerate(rows):
        if row[1] == "Journal entry":
            for c in (6, 13):
                b.put(ws_log, 5 + i, c, row[c], MONEY, "tblLog")
    ws_log.data_validation(5, 11, end, 11, {"validate": "list", "source": ["Approve", "Override", "Reject"], "error_message": "Choose Approve, Override or Reject."})
    ws_log.data_validation(5, 15, end, 15, {"validate": "date", "criteria": ">=", "value": close, "error_message": "Enter a date on or after the month end."})
    b.flag(ws_log, f"I6:I{end + 1}", ["Low"])
    b.flag(ws_log, f"Q6:Q{end + 1}", ["Waiting", "Enter", "Choose", "Add"])
    b.flag(ws_log, f"Q6:Q{end + 1}", ["Approve", "Override", "Accepted"], bad=False)
    b.flag(ws_log, f"H6:H{end + 1}", ["Not in chart"])
    ws_log.freeze_panes(5, 3)

    # ---------- AP Data
    gid = {x["line_id"]: g["id"] for g in groups.values() for x in g["lines"]}
    order = sorted(pays, key=lambda p: (p["department"], p["paid_date"], p["vendor"], p["invoice_number"], p["line_id"]))
    rows = [[p["line_id"], p["vendor"], p["invoice_number"], d(p["invoice_date"]), d(p["paid_date"]), p["check_number"], p["department"],
             p["cost_center"], p["city_object"], float(p["amount"]), gid[p["line_id"]],
             f"={L('[@[Coding group]]', 'tblLog[ID]', 'tblLog[Final value]', chr(34) + 'Not coded' + chr(34))}",
             f"={L('[@[Final account]]', 'tblChart[Account]', 'tblChart[Account name]', chr(34) + 'Not in chart' + chr(34))}",
             float(p["invoice_total"]), p["source_file"], int(p["source_row"])] for p in order]
    end = b.table(ws_ap, "tblAP", 4, 0, [("Line ID", None), ("Vendor", None), ("Invoice number", None), ("Invoice date", DAY), ("Paid date", DAY),
          ("Check", None), ("Department", None), ("Cost center", None), ("City description", None), ("Amount", MONEY), ("Coding group", None),
          ("Final account", "0"), ("Account name", None), ("Invoice total", MONEY), ("Source file", None), ("Source row", "0")], rows)
    ws_ap.ignore_errors({"number_stored_as_text": f"A1:P{end + 1}"})
    b.flag(ws_ap, f"M6:M{end + 1}", ["Not in chart"])
    ws_ap.freeze_panes(5, 2)
    ap_rows = len(rows)

    # ---------- Vendors and Accounts
    vendors = sorted({(p["vendor"], "Real") for p in pays} | {(o["vendor"], "Simulated") for o in opens}, key=lambda v: v[0].lower())
    b.section(ws_va, 3, 0, "Look up a vendor")
    b.put(ws_va, 4, 0, "CINTAS CORPORATION", font_color="#0000FF", bg_color=INPUT_FILL)
    b.put(ws_va, 4, 1, f"={L('A5', 'tblVendors[Vendor]', 'tblVendors[Paid in June]', chr(34) + 'Vendor not found' + chr(34))}", MONEY)
    ws_va.write(4, 2, "Type any vendor name in the yellow cell.", b.fmt(font_color=GREY))
    vr = [[v, t, "=SUMIFS(tblAP[Amount],tblAP[Vendor],[@Vendor])", "=COUNTIFS(tblAP[Vendor],[@Vendor])",
           f"={L('[@Vendor]', 'tblAP[Vendor]', 'tblAP[Final account]', L('[@Vendor]', 'tblOpen[Vendor]', 'tblOpen[Recorded account]', chr(34) + 'None' + chr(34)))}",
           f"={L('[@[First account]]', 'tblChart[Account]', 'tblChart[Account name]', chr(34) + 'Not in chart' + chr(34))}"] for v, t in vendors]
    vend = b.table(ws_va, "tblVendors", 6, 0, [("Vendor", None), ("Data", None), ("Paid in June", MONEY), ("Lines", "0"), ("First account", "0"), ("Account name", None)], vr)
    cr = [[a, names[a], kinds[a], "=SUMIFS(tblAP[Amount],tblAP[Final account],[@Account])"] for a in names]
    b.table(ws_va, "tblChart", 6, 7, [("Account", "0"), ("Account name", None), ("Type", None), ("June payments", MONEY)], cr)
    ws_va.freeze_panes(7, 0)

    # ---------- Bank Rec
    b.section(ws_bank, 3, 0, "Reconciliation at " + f"{close:%B} {close.day}, {close.year}")
    rec = [("Balance per bank statement", control["bank_closing"], "Typed from the statement's last line"),
           ("Add: deposits in transit", '=SUMIFS(tblBook[Book amount],tblBook[Status],"Deposit in transit")', "In the books, not yet on the statement"),
           ("Less: outstanding checks", '=SUMIFS(tblBook[Book amount],tblBook[Status],"Outstanding check")', "Written in June, not yet cashed"),
           ("Adjusted bank balance", "=SUM(B5:B7)", ""),
           ("Balance per books, before entries", "='Trial Balance'!H6", "Unadjusted cash on the Trial Balance"),
           ("Bank items not in the books", '=SUMIFS(tblBank[Amount],tblBank[Status],"Not in books")', "Needs a journal entry"),
           ("Adjusted book balance", "=SUM(B9:B10)", ""),
           ("Difference", "=ROUND(B8-B11,2)", "Must be zero. A difference is reported, never plugged."),
           ("Statement check: opening + activity - closing", "=ROUND(G9+SUM(tblBank[Amount])-B5,2)", "Must be zero")]
    for i, (a, f, note) in enumerate(rec):
        bold = a.startswith(("Adjusted", "Difference"))
        b.put(ws_bank, 4 + i, 0, a, bold=bold)
        b.put(ws_bank, 4 + i, 1, f, MONEY, bold=bold, **({"top": 1} if bold else {}))
        ws_bank.write(4 + i, 3, note, b.fmt(font_color=GREY))
    ws_bank.set_column(0, 0, 42, b.fmt())
    for i, (a, f) in enumerate([("Matched items", '=COUNTIFS(tblBook[Status],"Matched")'), ("Outstanding or in transit", '=COUNTIFS(tblBook[Status],"Outstanding check")+COUNTIFS(tblBook[Status],"Deposit in transit")'),
                                ("On the statement only", '=COUNTIFS(tblBank[Status],"Not in books")'), ("Amount differs", '=COUNTIFS(tblBook[Status],"Amount differs")')]):
        b.put(ws_bank, 4 + i, 5, a)
        b.put(ws_bank, 4 + i, 6, f, "0")
    b.put(ws_bank, 8, 5, "Statement opening balance")
    b.put(ws_bank, 8, 6, control["bank_opening"], MONEY)
    top = 15
    for c, t in ((0, "Book items"), (9, "Bank statement lines"), (16, "Other cash activity (posted to the ledger)")):
        b.section(ws_bank, top - 1, c, t)
    checks = {}
    for p in pays:
        checks.setdefault(p["check_number"], p)
    br = [[p["check_number"], "Vendor check", d(p["paid_date"]), p["vendor"], "=-SUMIFS(tblAP[Amount],tblAP[Check],[@Reference])"] for p in sorted(checks.values(), key=lambda p: (p["paid_date"], p["check_number"]))]
    br += [[x["reference"], "Other", d(x["date"]), f"{x['description']} ({'Parking' if x['department'] == PARK else 'Public Works'})",
            "=SUMIFS(tblCash[Amount],tblCash[Reference],[@Reference])"] for x in cash]
    for r in br:
        r += [f"={L('[@Reference]', 'tblBank[Reference]', 'tblBank[Amount]', chr(34) + 'Not on statement' + chr(34))}",
              '=IF(ISNUMBER([@[Bank amount]]),ROUND([@[Book amount]]-[@[Bank amount]],2),"")',
              '=IF(ISNUMBER([@[Bank amount]]),IF([@Difference]=0,"Matched","Amount differs"),IF([@[Book amount]]<0,"Outstanding check","Deposit in transit"))']
    end = b.table(ws_bank, "tblBook", top, 0, [("Reference", None), ("Type", None), ("Date", DAY), ("Payee", None), ("Book amount", MONEY),
                  ("Bank amount", MONEY), ("Difference", MONEY), ("Status", None)], br)
    b.table(ws_bank, "tblBank", top, 9, [("Date", DAY), ("Reference", None), ("Description", None), ("Amount", MONEY), ("Source", None), ("Status", None)],
            [[d(x["date"]), x["reference"], x["description"], float(x["amount"]), x["source_row"],
              '=IF(COUNTIFS(tblBook[Reference],[@Reference])=0,"Not in books","Matched")'] for x in bank])
    b.table(ws_bank, "tblCash", top, 16, [("Date", DAY), ("Reference", None), ("Description", None), ("Department", None), ("Account", "0"), ("Amount", MONEY)],
            [[d(x["date"]), x["reference"], x["description"], x["department"], int(x["gl_account"]), float(x["amount"])] for x in cash])
    ws_bank.ignore_errors({"number_stored_as_text": f"A{top}:V{top + 80}"})
    b.flag(ws_bank, f"H{top + 2}:H{end + 1}", ["Outstanding", "transit", "differs"])
    b.flag(ws_bank, f"O{top + 2}:O{top + 1 + len(bank)}", ["Not in books"])

    # ---------- Journal Entries
    jr = []
    amt = L("[@JE]", "tblLog[ID]", "tblLog[Final value]", "0")
    for e in entries:
        for side in ("debit", "credit"):
            jr.append([e["id"], e.get(f"{side}_department", e["department"]), e[side], f"={L('[@Account]', 'tblChart[Account]', 'tblChart[Account name]', chr(34) + 'Not in chart' + chr(34))}",
                       f"=ROUND({amt},2)" if side == "debit" else "", f"=ROUND({amt},2)" if side == "credit" else "", e["title"], e["source"], "Claude (AI)",
                       f"={L('[@JE]', 'tblLog[ID]', 'tblLog[Status]', chr(34) + 'Not in log' + chr(34))}",
                       f"={L('[@JE]', 'tblLog[ID]', 'tblLog[Reviewer]', chr(34) * 2)}&\"\"",
                       '=IF(OR([@Decision]="Approve",[@Decision]="Override"),1,0)', '=IF([@Decision]="Reject",0,1)'])
    b.put(ws_je, 3, 0, "Check")
    b.put(ws_je, 3, 1, '=IF(ROUND(SUM(tblJE[Debit])-SUM(tblJE[Credit]),2)=0,"Debits equal credits","Out of balance")', bold=True)
    b.put(ws_je, 3, 3, "Total debits and credits")
    b.put(ws_je, 3, 4, "=SUM(tblJE[Debit])", MONEY)
    b.put(ws_je, 3, 5, "=SUM(tblJE[Credit])", MONEY)
    end = b.table(ws_je, "tblJE", 5, 0, [("JE", None), ("Department", None), ("Account", "0"), ("Account name", None), ("Debit", MONEY), ("Credit", MONEY),
                  ("Description", None), ("Support", None), ("Prepared by", None), ("Decision", None), ("Reviewer", None), ("Posted", "0"), ("Live", "0")],
                  jr, wrap=("Description", "Support"))
    for i, row in enumerate(jr):  # formulas here, not input cells
        for c in (9, 10):
            b.put(ws_je, 6 + i, c, row[c], None, "tblJE")
    b.put(ws_je, end + 2, 0, "Posted = 1 once approved. Live = 1 unless rejected; it feeds the \"if all pending are approved\" figures.", font_color=GREY)
    b.flag(ws_je, f"J7:J{end + 1}", ["Waiting", "Enter", "Choose", "Add", "Reject"])
    b.flag(ws_je, f"J7:J{end + 1}", ["Approve", "Override"], bad=False)
    b.flag(ws_je, "B4", ["Out of balance"])
    ws_je.freeze_panes(6, 1)

    # ---------- Fixed Assets and Prepaids
    span = lambda a, z: f"(YEAR({z})-YEAR({a}))*12+MONTH({z})-MONTH({a})"
    b.section(ws_fa, 3, 0, "Fixed asset register")
    fr = [[a["asset_id"], a["description"], a["department"], d(a["in_service"]), num(a["cost"]), num(a["salvage"]), num(a["life_years"]),
           "=ROUND(SLN([@Cost],[@Salvage],[@[Life (years)]]*12),2)", "=" + span("[@[In service]]", "EOMONTH(CloseDate,-1)"),
           "=" + span("[@[In service]]", "CloseDate"), "=MIN([@[Monthly SLN]]*[@[Months to May]],[@Cost]-[@Salvage])",
           "=MIN([@[Monthly SLN]]*[@[Months to June]],[@Cost]-[@Salvage])", "=ROUND([@[Accumulated June]]-[@[Accumulated May]],2)", "=[@Cost]-[@[Accumulated June]]"] for a in assets]
    end = b.table(ws_fa, "tblFA", 4, 0, [("Asset ID", None), ("Description", None), ("Department", None), ("In service", DAY), ("Cost", WHOLE), ("Salvage", WHOLE),
                  ("Life (years)", "0"), ("Monthly SLN", MONEY), ("Months to May", "0"), ("Months to June", "0"), ("Accumulated May", MONEY),
                  ("Accumulated June", MONEY), ("June depreciation", MONEY), ("Book value", MONEY)], fr)
    r = end + 2
    b.section(ws_fa, r, 0, "June additions (real City payments coded to 1500)")
    b.heads(ws_fa, r + 1, 0, ["", "Vendor", "", "", "Amount"], text=(1,))
    adders = sorted({k[0] for k in groups if k[1].startswith("Acquisitions")})
    first = r + 2
    for i, v in enumerate(adders):
        b.put(ws_fa, first + i, 1, v)
        b.put(ws_fa, first + i, 4, f"=SUMIFS(tblAP[Amount],tblAP[Vendor],B{first + i + 1},tblAP[Final account],1500)", MONEY)
    r = first + len(adders)
    b.put(ws_fa, r, 1, "Any other vendor coded to 1500")
    b.put(ws_fa, r, 4, f"=SUMIFS(tblAP[Amount],tblAP[Final account],1500)-SUM(E{first + 1}:E{r})", MONEY)
    b.put(ws_fa, r + 1, 1, "Total additions", bold=True)
    b.put(ws_fa, r + 1, 4, f"=SUM(E{first + 1}:E{r + 1})", MONEY, bold=True, top=1)
    add_cell = f"'Fixed Assets and Prepaids'!$E${r + 2}"
    b.put(ws_fa, r + 2, 1, "June additions start depreciating in July, so they add nothing to June expense.", font_color=GREY)
    r += 4
    b.section(ws_fa, r, 0, "Prepaid schedule")
    pr = [[p["prepaid_id"], p["description"], p["department"], d(p["start"]), num(p["amount"]), d(p["end"]), int(p["gl_account"]),
           "=" + span("[@Start]", "[@End]") + "+1", "=ROUND([@Amount]/[@Months],2)", "=MIN([@Months],MAX(0," + span("[@Start]", "EOMONTH(CloseDate,-1)") + "+1))",
           "=IF([@[Used by May]]=[@Months],[@Amount],[@Monthly]*[@[Used by May]])",
           "=IF(MIN([@Months],MAX(0," + span("[@Start]", "CloseDate") + "+1))=[@Months],[@Amount],[@Monthly]*MIN([@Months],MAX(0," + span("[@Start]", "CloseDate") + "+1)))",
           "=ROUND([@[Expensed by June]]-[@[Expensed by May]],2)", "=[@Amount]-[@[Expensed by June]]"] for p in prepaid]
    b.table(ws_fa, "tblPP", r + 1, 0, [("Prepaid ID", None), ("Description", None), ("Department", None), ("Start", DAY), ("Amount", MONEY), ("End", DAY),
            ("Account", "0"), ("Months", "0"), ("Monthly", MONEY), ("Used by May", "0"), ("Expensed by May", MONEY), ("Expensed by June", MONEY),
            ("June expense", MONEY), ("Left at June 30", MONEY)], pr)

    # ---------- AP Aging and Spend
    b.section(ws_age, 3, 0, "Aging of open invoices by vendor (simulated)")
    buckets = ["Not yet due", "1-30 days", "31-60 days", "61-90 days", "Over 90 days"]
    b.heads(ws_age, 4, 0, ["Vendor", "Total owed"] + buckets)
    names_open = sorted({o["vendor"] for o in opens})
    for i, v in enumerate(names_open):
        r = 5 + i
        b.put(ws_age, r, 0, v)
        b.put(ws_age, r, 1, f"=SUM(C{r + 1}:G{r + 1})", MONEY)
        for j, k in enumerate(buckets):
            b.put(ws_age, r, 2 + j, f'=SUMIFS(tblOpen[Supported amount],tblOpen[Vendor],$A{r + 1},tblOpen[Bucket],"{k}")', MONEY)
    r = 5 + len(names_open)
    b.put(ws_age, r, 0, "Total", bold=True, top=1)
    for j in range(6):
        col = "BCDEFG"[j]
        b.put(ws_age, r, 1 + j, f"=SUM({col}6:{col}{r})", MONEY, bold=True, top=1)
    b.put(ws_age, r + 1, 0, "Share of total")
    for j in range(5):
        b.put(ws_age, r + 1, 2 + j, f"=IF($B{r + 1}=0,0,{'CDEFG'[j]}{r + 1}/$B{r + 1})", PCT)
    r += 4
    b.section(ws_age, r - 1, 0, "June spend: ten largest vendors by department (real City data)")
    b.heads(ws_age, r, 0, ["Vendor", "Total", "Public Works", "Parking"])
    totals = defaultdict(float)
    for p in pays:
        totals[p["vendor"]] += float(p["amount"])
    first = r + 1
    for i, v in enumerate(sorted(totals, key=lambda v: -totals[v])[:10]):
        q = first + i
        b.put(ws_age, q, 0, v, text_wrap=True)
        b.put(ws_age, q, 1, f"=SUM(C{q + 1}:D{q + 1})", MONEY)
        for j, dep in enumerate((DPW, PARK)):
            b.put(ws_age, q, 2 + j, f'=SUMIFS(tblAP[Amount],tblAP[Vendor],$A{q + 1},tblAP[Department],"{dep}")', MONEY)
    q = first + 10
    b.put(ws_age, q, 0, "All other vendors")
    b.put(ws_age, q, 1, f"=SUM(C{q + 1}:D{q + 1})", MONEY)
    b.put(ws_age, q + 1, 0, "Total", bold=True, top=1)
    for j, dep in enumerate((DPW, PARK)):
        c = "CD"[j]
        b.put(ws_age, q, 2 + j, f'=SUMIFS(tblAP[Amount],tblAP[Department],"{dep}")-SUM({c}{first + 1}:{c}{q})', MONEY)
    for j in range(3):
        c = "BCD"[j]
        b.put(ws_age, q + 1, 1 + j, f"=SUM({c}{first + 1}:{c}{q + 1})", MONEY, bold=True, top=1)
    spend_cell = f"'AP Aging and Spend'!$B${q + 2}"
    r = q + 4
    b.section(ws_age, r - 1, 0, "Invoice PDFs compared with the open invoice list (simulated)")
    keyf = lambda c: f'=LEFT({c},2)&VALUE(SUBSTITUTE(MID({c},3,20),"-",""))'
    month_end_for = lambda p: service_end(p["service"])
    pr = [[p["vendor"], p["description"], p["invoice_number"], keyf("[@[Invoice number]]"), d(p["invoice_date"]), month_end_for(p), p["department"], p["source_file"], 1, "Yes" if p["lines_add_up"] == "True" else "No",
           float(p["amount"]), f"={L('[@[Invoice key]]', 'tblOpen[Invoice key]', 'tblOpen[Recorded amount]', chr(34) + 'Not on list' + chr(34))}",
           '=IF(ISNUMBER([@[Listed amount]]),ROUND([@[Listed amount]]-[@[PDF amount]],2),"")',
           '=IF(ISNUMBER([@[Listed amount]]),IF([@[Work done by]]>CloseDate,"Not June, on list",IF([@Difference]=0,"Agrees","Amount differs")),IF([@[Work done by]]<=CloseDate,"Accrue","Next month"))'] for p in pdfs]
    end = b.table(ws_age, "tblPDF", r, 0, [("Vendor", None), ("Description", None), ("Invoice number", None), ("Invoice key", None), ("Invoice date", DAY),
                  ("Work done by", DAY), ("Department", None), ("File", None), ("Page", "0"), ("Lines add up", None), ("PDF amount", MONEY), ("Listed amount", MONEY),
                  ("Difference", MONEY), ("Result", None)], pr, wrap=("Description",))
    b.flag(ws_age, f"N{r + 2}:N{end + 1}", ["differs", "Accrue", "Not June"])
    b.flag(ws_age, f"N{r + 2}:N{end + 1}", ["Agrees"], bad=False)
    r = end + 3
    b.section(ws_age, r - 1, 0, "Open invoice list (simulated)")
    def account_for(text):
        return next(x["account"] for x in judge["open_invoice_coding"] if matches(x["description"], text))
    rows = [[o["vendor"], o["description"], o["invoice_number"], keyf("[@[Invoice number]]"), d(o["invoice_date"]), d(o["due_date"]), o["department"],
             "Extra copy of " + by_line[extra_of[o["line_id"]]]["invoice_number"] if o["line_id"] in extra_of else "", int(o["recorded_account"]), account_for(o["description"]),
             float(o["amount"]), f"={L('[@[Invoice key]]', 'tblPDF[Invoice key]', 'tblPDF[PDF amount]', chr(34) + 'No PDF' + chr(34))}",
             f'=IF(OR([@[Duplicate note]]<>"",{L("[@[Invoice key]]", "tblPDF[Invoice key]", "tblPDF[Work done by]", "0")}>CloseDate),0,IF(ISNUMBER([@[PDF amount]]),[@[PDF amount]],[@[Recorded amount]]))',
             '=IF([@[Recorded account]]=[@[AI account]],"Agrees","Recode")', "=COUNTIFS(tblOpen[Vendor],[@Vendor],tblOpen[Invoice key],[@[Invoice key]])",
             "=MAX(0,CloseDate-[@[Due date]])",
             '=IF([@[Days past due]]=0,"Not yet due",IF([@[Days past due]]<=30,"1-30 days",IF([@[Days past due]]<=60,"31-60 days",IF([@[Days past due]]<=90,"61-90 days","Over 90 days"))))',
             o["line_id"]] for o in opens]
    end = b.table(ws_age, "tblOpen", r, 0, [("Vendor", None), ("Description", None), ("Invoice number", None), ("Invoice key", None), ("Invoice date", DAY), ("Due date", DAY),
                  ("Department", None), ("Duplicate note", None), ("Recorded account", "0"), ("AI account", "0"), ("Recorded amount", MONEY), ("PDF amount", MONEY),
                  ("Supported amount", MONEY), ("Coding check", None), ("Copies", "0"), ("Days past due", "0"), ("Bucket", None), ("Line ID", None)], rows, wrap=("Description",))
    b.flag(ws_age, f"N{r + 2}:N{end + 1}", ["Recode"])
    b.flag(ws_age, f"H{r + 2}:H{end + 1}", ["Extra"])
    ws_age.conditional_format(f"O{r + 2}:O{end + 1}", {"type": "cell", "criteria": ">", "value": 1, "format": b.wb.add_format({"bg_color": "#FBE3E1", "font_color": "#9C1C12"})})
    ws_age.set_column(8, 9, 11, b.fmt())

    # ---------- Trial Balance
    b.heads(ws_tb, 4, 0, ["Account", "Account name", "Type", "Balance May 31", "June other cash", "June vendor payments", "Open invoices recorded",
                          "Unadjusted June 30", "Adjusting debits", "Adjusting credits", "Adjusted June 30", "If all pending are approved"], text=(1, 2))
    ws_tb.set_row(4, 32)
    row_of = {}
    for i, a in enumerate(tb):
        r, acct = 5 + i, int(a["gl_account"])
        row_of[acct] = r + 1
        x = f"$A{r + 1}"
        b.put(ws_tb, r, 0, acct, "0", align="left")
        b.put(ws_tb, r, 1, a["account_name"])
        b.put(ws_tb, r, 2, a["type"])
        b.put(ws_tb, r, 3, float(a["balance_2020_05_31"]), MONEY)
        b.put(ws_tb, r, 4, "=SUM(tblCash[Amount])" if acct == 1010 else f"=-SUMIFS(tblCash[Amount],tblCash[Account],{x})", MONEY)
        b.put(ws_tb, r, 5, "=-SUM(tblAP[Amount])" if acct == 1010 else f"=SUMIFS(tblAP[Amount],tblAP[Final account],{x})", MONEY)
        b.put(ws_tb, r, 6, "=-SUM(tblOpen[Recorded amount])" if acct == 2010 else f"=SUMIFS(tblOpen[Recorded amount],tblOpen[Recorded account],{x})", MONEY)
        b.put(ws_tb, r, 7, f"=SUM(D{r + 1}:G{r + 1})", MONEY)
        b.put(ws_tb, r, 8, f"=SUMIFS(tblJE[Debit],tblJE[Account],{x},tblJE[Posted],1)", MONEY)
        b.put(ws_tb, r, 9, f"=SUMIFS(tblJE[Credit],tblJE[Account],{x},tblJE[Posted],1)", MONEY)
        b.put(ws_tb, r, 10, f"=H{r + 1}+I{r + 1}-J{r + 1}", MONEY)
        b.put(ws_tb, r, 11, f"=H{r + 1}+SUMIFS(tblJE[Debit],tblJE[Account],{x},tblJE[Live],1)-SUMIFS(tblJE[Credit],tblJE[Account],{x},tblJE[Live],1)", MONEY)
    last = 5 + len(tb)
    b.put(ws_tb, last, 1, "Total (each balance column must be zero)", bold=True, top=1)
    for j in range(3, 12):
        c = "ABCDEFGHIJKL"[j]
        b.put(ws_tb, last, j, f"=ROUND(SUM({c}6:{c}{last}),2)", MONEY, bold=True, top=1)
    ws_tb.freeze_panes(5, 2)
    T = lambda acct, col: f"'Trial Balance'!${col}${row_of[acct]}"

    # ---------- Budget vs Actual
    notes = judge.get("variance_explanations", {})
    rows = []
    for x in budget:
        dep, acct = x["department"], int(x["gl_account"])
        n = notes.get(f"{dep}|{acct}", {})
        rows.append([dep, acct, f"={L('[@Account]', 'tblChart[Account]', 'tblChart[Account name]', chr(34) + 'Not in chart' + chr(34))}", num(x["june_2020_budget"]),
                     "=SUMIFS(tblAP[Amount],tblAP[Department],[@Department],tblAP[Final account],[@Account])"
                     "+SUMIFS(tblOpen[Recorded amount],tblOpen[Department],[@Department],tblOpen[Recorded account],[@Account])"
                     "-SUMIFS(tblCash[Amount],tblCash[Department],[@Department],tblCash[Account],[@Account])"
                     "+SUMIFS(tblJE[Debit],tblJE[Department],[@Department],tblJE[Account],[@Account],tblJE[Live],1)"
                     "-SUMIFS(tblJE[Credit],tblJE[Department],[@Department],tblJE[Account],[@Account],tblJE[Live],1)",
                     "=[@Actual]-[@Budget]", "=IF([@Budget]=0,0,[@Variance]/[@Budget])",
                     '=IF(AND(ABS([@Variance])>=VarAmt,ABS([@[Variance %]])>=VarPct),"Explain","OK")', n.get("text", ""), n.get("actual", ""),
                     '=IF([@Flag]="OK","",IF([@Explanation]="","Needs explanation",IF(ABS([@Actual]-[@[Actual when written]])>1,"Numbers changed","Explained")))'])
    end = b.table(ws_bva, "tblBVA", 4, 0, [("Department", None), ("Account", "0"), ("Account name", None), ("Budget", WHOLE), ("Actual", WHOLE), ("Variance", WHOLE),
                  ("Variance %", PCT), ("Flag", None), ("Explanation", None), ("Actual when written", MONEY), ("Status", None)], rows, wrap=("Explanation",))
    b.put(ws_bva, end + 1, 0, "Total", bold=True, top=1)
    for j, c in ((3, "Budget"), (4, "Actual"), (5, "Variance")):
        b.put(ws_bva, end + 1, j, f"=SUM(tblBVA[{c}])", WHOLE, bold=True, top=1)
    bva_total = f"'Budget vs Actual'!$E${end + 2}"
    b.put(ws_bva, end + 3, 0, "Positive variance = spent more than budget. Capital accounts 1500 and 1600 are included because they use budget.", font_color=GREY)
    b.put(ws_bva, end + 4, 0, "\"Numbers changed\" means an override moved the actual after the explanation was written, so read it again.", font_color=GREY)
    b.flag(ws_bva, f"K6:K{end + 1}", ["Needs", "changed"])
    ws_bva.freeze_panes(5, 3)

    # ---------- Checklist
    tr = [[i + 1, t["task"], t["owner"], t["status"], "", "", t.get("where", "")] for i, t in enumerate(judge["checklist"])]
    b.put(ws_do, 3, 1, '=COUNTIFS(tblTasks[Status],"Done")&" of "&ROWS(tblTasks[Status])&" tasks done"', bold=True)
    end = b.table(ws_do, "tblTasks", 5, 0, [("No.", "0"), ("Task", None), ("Owner", None), ("Status", None), ("Signed off by", None), ("Date", DAY), ("Where", None)], tr, wrap=("Task",))
    for i in range(len(tr)):
        for c in (4, 5):
            ws_do.write_blank(6 + i, c, None, b.fmt(bg_color=INPUT_FILL, font_color="#0000FF", num_format=DAY if c == 5 else "General"))
    ws_do.data_validation(6, 3, end, 3, {"validate": "list", "source": ["Not started", "In progress", "Done"]})
    b.flag(ws_do, f"D7:D{end + 1}", ["Done"], bad=False)
    b.flag(ws_do, f"D7:D{end + 1}", ["Not started"])

    # ---------- Summary
    ws = ws_sum
    ws.write(0, 0, f"Month-end close: {label}", b.fmt(bold=True, font_size=16, font_color=NAVY))
    b.section(ws, 4, 0, "Settings")
    for i, (t, v, f) in enumerate([("Month end", close, DAY), ("Approval limit: a line this large needs a person", 100000, "$#,##0"),
                                   ("Explain variances over this percent", 0.10, "0%"), ("and over this amount", 10000, "$#,##0")]):
        b.put(ws, 5 + i, 0, t)
        b.put(ws, 5 + i, 1, v, f, bg_color=INPUT_FILL)
    b.section(ws, 10, 0, "Close status")
    b.put(ws, 11, 0, "Status", bold=True)
    b.put(ws, 11, 1, '=IF(COUNTIFS(D31:D42,"FAIL")>0,"Tie-out failure",IF(B13>0,"Waiting for review",IF(COUNTIFS(D31:D42,"OK")=ROWS(D31:D42),"Ready to sign off","Entries pending")))', bold=True)
    b.put(ws, 12, 0, "Items waiting for a person")
    waiting = '(tblLog[Status]="Waiting")+(LEFT(tblLog[Status],3)="Add")+(LEFT(tblLog[Status],5)="Enter")+(LEFT(tblLog[Status],6)="Choose")'
    b.put(ws, 12, 1, f"=SUMPRODUCT({waiting})", "0")
    b.put(ws, 13, 0, "Low-confidence suggestions")
    b.put(ws, 13, 1, '=COUNTIFS(tblLog[Confidence],"Low")', "0")
    b.put(ws, 14, 0, "Variances still to explain")
    b.put(ws, 14, 1, '=COUNTIFS(tblBVA[Status],"Needs explanation")+COUNTIFS(tblBVA[Status],"Numbers changed")', "0")
    b.put(ws, 15, 0, "Checklist")
    b.put(ws, 15, 1, "=Checklist!B4")
    b.section(ws, 17, 0, "Key numbers")
    keys = [("Real City payments, June", "=SUM(tblAP[Amount])", MONEY), ("Real payment lines", "=ROWS(tblAP[Amount])", "0"),
            ("Cash, adjusted if all pending are approved", f"={T(1010, 'L')}", MONEY), ("Accounts payable, same basis", f"=-{T(2010, 'L')}", MONEY),
            ("Spend against budget (over is positive)", f"={bva_total}-SUM(tblBVA[Budget])", MONEY),
            ("Proposed entries, total debits", "=SUM(tblJE[Debit])", MONEY), ("Entries approved so far", "=SUM(tblJE[Posted])/2", "0")]
    for i, (t, f, s) in enumerate(keys):
        b.put(ws, 18 + i, 0, t)
        b.put(ws, 18 + i, 1, f, s)
    b.put(ws, 17, 2, "Raw file control", font_color=GREY, align="right")
    b.put(ws, 18, 2, control["payment_total"], MONEY)
    b.put(ws, 19, 2, control["payment_lines"], "0")
    b.section(ws, 28, 0, "Tie-outs")
    b.heads(ws, 29, 0, ["Check", "Difference now", "If all pending are approved", "Result", "Compares"], text=(3, 4))
    corrected = "SUM(tblOpen[Supported amount])"
    accrue = 'SUMIFS(tblPDF[PDF amount],tblPDF[Result],"Accrue")'
    cost = f"SUM(tblFA[Cost])+{add_cell}"
    pl = [a for a in row_of if kinds[a] == "Expense"] + [1500, 1600]
    active = lambda col: "+".join(f"{T(a, col)}-{T(a, 'D')}" for a in pl)
    ties = [("Payment lines match the City file", "=ROUND(SUM(tblAP[Amount])-C19,2)", None, "AP Data to raw file total"),
            ("Payment line count matches the City file", "=ROWS(tblAP[Amount])-C20", None, "AP Data to raw file rows"),
            ("Trial balance adds to zero", f"='Trial Balance'!K{last + 1}", f"='Trial Balance'!L{last + 1}", "All accounts"),
            ("Journal entries: debits equal credits", "=ROUND(SUM(tblJE[Debit])-SUM(tblJE[Credit]),2)", None, "Journal Entries"),
            ("Bank reconciliation", "='Bank Rec'!B12", None, "Adjusted bank to adjusted books"),
            ("Cash on the trial balance", f"=ROUND({T(1010, 'K')}-'Bank Rec'!B8,2)", f"=ROUND({T(1010, 'L')}-'Bank Rec'!B8,2)", "Ledger to adjusted bank"),
            ("Accounts payable", f"=ROUND(-{T(2010, 'K')}-{corrected},2)", f"=ROUND(-{T(2010, 'L')}-{corrected},2)", "Ledger to supported invoices"),
            ("Accrued liabilities", f"=ROUND(-{T(2100, 'K')}-{accrue},2)", f"=ROUND(-{T(2100, 'L')}-{accrue},2)", "Ledger to unlisted June invoices"),
            ("Fixed asset cost", f"=ROUND({T(1500, 'K')}-({cost}),2)", f"=ROUND({T(1500, 'L')}-({cost}),2)", "Ledger to register plus additions"),
            ("Accumulated depreciation", f"=ROUND(-{T(1510, 'K')}-SUM(tblFA[Accumulated June]),2)", f"=ROUND(-{T(1510, 'L')}-SUM(tblFA[Accumulated June]),2)", "Ledger to register"),
            ("Prepaid expenses", f"=ROUND({T(1310, 'K')}-SUM(tblPP[Left at June 30]),2)", f"=ROUND({T(1310, 'L')}-SUM(tblPP[Left at June 30]),2)", "Ledger to schedule"),
            ("Budget vs Actual covers all spend", f"=ROUND({bva_total}-({active('L')}),2)", None, "Tab total to ledger activity")]
    for i, (t, now, later, what) in enumerate(ties):
        r = 30 + i
        b.put(ws, r, 0, t)
        b.put(ws, r, 1, now, MONEY)
        b.put(ws, r, 2, later or f"=B{r + 1}", MONEY)
        b.put(ws, r, 3, f'=IF(B{r + 1}=0,"OK",IF(C{r + 1}=0,"Waiting on approval","FAIL"))', bold=True)
        b.put(ws, r, 4, what, font_color=GREY)
    ws.set_column(4, 4, 34, b.fmt())
    b.flag(ws, "D31:D42", ["OK"], bad=False)
    b.flag(ws, "D31:D42", ["FAIL"])
    ws.conditional_format("D31:D42", {"type": "formula", "criteria": '=D31="Waiting on approval"', "format": b.wb.add_format({"bg_color": "#FFF3CD", "font_color": "#7A5200"})})
    b.put(ws, 43, 0, "Spend tables agree with AP Data")
    b.put(ws, 43, 1, f"=ROUND({spend_cell}-SUM(tblAP[Amount]),2)", MONEY)
    b.section(ws, 44, 0, "About this file")
    for i, t in enumerate(judge["about"]):
        ws.merge_range(45 + i, 0, 45 + i, 4, t, b.fmt(text_wrap=True))
        ws.set_row(45 + i, 28)
    b.section(ws, 4, 6, "June budget and actual by category (both departments)")
    b.heads(ws, 5, 6, ["Category", "Budget", "Actual"])
    cats = [(t, a) for t, a in judge["chart_categories"]]
    for i, (t, accts) in enumerate(cats):
        b.put(ws, 6 + i, 6, t)
        for j, c in enumerate(("Budget", "Actual")):
            b.put(ws, 6 + i, 7 + j, "=" + "+".join(f"SUMIFS(tblBVA[{c}],tblBVA[Account],{a})" for a in accts), WHOLE)
    n = len(cats)
    ch = b.wb.add_chart({"type": "bar"})
    for j, (c, color) in enumerate((("Budget", "#f47230"), ("Actual", "#257de0"))):
        ch.add_series({"name": ["Summary", 5, 7 + j], "categories": ["Summary", 6, 6, 5 + n, 6], "values": ["Summary", 6, 7 + j, 5 + n, 7 + j],
                       "fill": {"color": color}, "border": {"none": True}, "gap": 60, "overlap": -8})
    font = {"name": "Arial", "size": 9, "color": "#666666", "bold": False}
    ch.set_title({"name": "June spend against budget, $ thousands", "name_font": {"name": "Arial", "size": 12, "color": "#191919", "bold": True}, "overlay": False})
    ch.set_y_axis({"reverse": True, "num_font": font, "line": {"color": "#BBBBBB"}, "major_tick_mark": "none"})
    ch.set_x_axis({"num_font": font, "num_format": "#,##0,", "major_gridlines": {"visible": True, "line": {"color": "#E6E6E6", "width": .75}}, "line": {"none": True}, "label_position": "high"})
    ch.set_legend({"position": "top", "font": font})
    ch.set_size({"width": 600, "height": 400})
    ws.insert_chart(n + 8, 6, ch, {"description": "Bar chart of June budget and actual by spending category"})
    b.flag(ws, "B12", ["failure"])
    ws.conditional_format("B12", {"type": "formula", "criteria": '=OR(B12="Waiting for review",B12="Entries pending")', "format": b.wb.add_format({"bg_color": "#FFF3CD", "font_color": "#7A5200"})})
    b.flag(ws, "B12", ["Ready"], bad=False)
    b.wb.close()
    return ap_rows


def service_end(text):
    """'June 1 to June 30, 2020' -> 2020-06-30."""
    from datetime import datetime
    return datetime.strptime(text.split(" to ")[-1], "%B %d, %Y").date()


def calculate(path):
    """Let LibreOffice work out the test copy, and return {(sheet, row, column): value}."""
    with tempfile.TemporaryDirectory() as tmp:
        profile = Path(tmp) / "profile" / "user"
        profile.mkdir(parents=True)
        (profile / "registrymodifications.xcu").write_text(
            '<?xml version="1.0"?><oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
            '<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item></oor:items>')
        subprocess.run([shutil.which("soffice"), f"-env:UserInstallation=file://{profile.parent}", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                        "--outdir", tmp, str(path)], check=True, capture_output=True, timeout=180)
        wb = openpyxl.load_workbook(Path(tmp) / path.name, data_only=True)
        return {(ws.title, c.row - 1, c.column - 1): c.value for ws in wb for row in ws.iter_rows() for c in row if c.value is not None}


def main(month):
    out = ROOT / "output" / f"{month}_close.xlsx"
    out.parent.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        test = Path(tmp) / "test.xlsx"
        build(test, month, xlookup=False, results={})
        values = calculate(test)
    bad = {k: v for k, v in values.items() if isinstance(v, str) and v.startswith(("#", "Err:"))}
    if bad:
        raise SystemExit(f"{len(bad)} formula errors, for example {list(bad.items())[:8]}")
    results = {k: (v.toordinal() - date(1899, 12, 30).toordinal() if isinstance(v, date) else v) for k, v in values.items()}
    build(out, month, xlookup=True, results=defaultdict(str, results))
    (ROOT / "work" / month / "results.json").write_text(json.dumps([[*k, v] for k, v in values.items()], default=str))
    print("wrote", out)
    for r in range(30, 42):
        print("  ", *[values.get(("Summary", r, c), "") for c in range(4)], sep=" | ")


if __name__ == "__main__":
    main(sys.argv[1])
