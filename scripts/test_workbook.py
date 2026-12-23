"""Prove that reviewer decisions flow through the workbook. Works on temporary copies only.

  python scripts/test_workbook.py 2020-06
"""
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import openpyxl

from build_workbook import build, calculate

FIRST, TIES = 6, range(30, 42)


def run(source, tmp, name, changes, approve=False):
    """Apply {ID: (decision, override)} to the log, recalculate, and return a value getter."""
    wb = openpyxl.load_workbook(source)
    ws = wb["AI Review Log"]
    for r in range(FIRST, ws.max_row + 1):
        item = ws.cell(r, 1).value
        decision, override = changes.get(item, ("Approve", None) if approve else (None, None))
        if item and decision:
            ws.cell(r, 12).value, ws.cell(r, 13).value = decision, override
            ws.cell(r, 15).value, ws.cell(r, 16).value = "Test reviewer", datetime(2020, 7, 10)
    path = Path(tmp) / f"{name}.xlsx"
    wb.save(path)
    values = calculate(path)
    errors = [k for k, v in values.items() if isinstance(v, str) and v.startswith(("#", "Err:"))]
    assert not errors, (name, errors[:5])
    return values


def tb(values, account, column):
    row = next(k[1] for k, v in values.items() if k[0] == "Trial Balance" and k[2] == 0 and v == account)
    return values.get(("Trial Balance", row, column), 0)


def results(values):
    return {values[("Summary", r, 0)]: values[("Summary", r, 3)] for r in TIES}


def main(month):
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.xlsx"
        build(base, month, xlookup=False, results={})
        cases = 0

        def check(condition, text):
            nonlocal cases
            cases += 1
            print("PASS" if condition else "FAIL", text)
            if not condition:
                raise SystemExit(1)

        start = run(base, tmp, "start", {})
        check("FAIL" not in results(start).values(), "before review: no tie-out fails, some wait on approval")
        check(start[("Summary", 11, 1)] == "Waiting for review", "before review: status is Waiting for review")
        check(all(tb(start, a, 8) == 0 and tb(start, a, 9) == 0 for a in (1010, 2010, 6020)), "before review: nothing is posted")

        done = run(base, tmp, "all", {}, approve=True)
        check(set(results(done).values()) == {"OK"}, "all approved: every tie-out is OK")
        check(done[("Summary", 11, 1)] == "Ready to sign off", "all approved: status is Ready to sign off")

        moved = run(base, tmp, "override", {"C-003": ("Override", 1600)}, approve=True)
        shift = round(tb(moved, 1600, 10) - tb(done, 1600, 10), 2)
        check(shift > 0 and round(tb(done, 6050, 10) - tb(moved, 6050, 10), 2) == shift, f"override C-003 to 1600: {shift:,.2f} moves from repairs to street projects")
        check(set(results(moved).values()) == {"OK"}, "override C-003: tie-outs still OK")
        check(moved[("Summary", 14, 1)] >= 1, "override C-003: the old variance explanation is flagged")

        amount = run(base, tmp, "amount", {"JE-05": ("Override", 1.0)}, approve=True)
        check(results(amount)["Cash on the trial balance"] == "FAIL", "wrong bank fee amount: the cash tie-out fails")
        rejected = run(base, tmp, "reject", {"JE-04": ("Reject", None)}, approve=True)
        check(results(rejected)["Accrued liabilities"] == "FAIL", "rejected accrual: the accrued liabilities tie-out fails")
        typo = run(base, tmp, "typo", {"C-003": ("Override", 9999)}, approve=True)
        check(results(typo)["Trial balance adds to zero"] == "FAIL", "override to an account that does not exist: the trial balance fails")
        print(f"{cases} checks passed")


if __name__ == "__main__":
    main(sys.argv[1])
