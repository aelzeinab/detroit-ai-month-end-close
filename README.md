# AI-assisted month-end close: June 2020

Source files go into a folder. Claude reads, matches and codes them. An Excel workbook comes out, ready for a person to approve.

The example closes June 2020 for two City of Detroit departments, Public Works and Municipal Parking, using real public payment data and an invented ledger around it.

## Before and after

```mermaid
flowchart LR
  subgraph Before["By hand"]
    A1[Open each file] --> A2[Type lines into Excel] --> A3[Look up accounts] --> A4[Tick the bank statement] --> A5[Draft entries] --> A6[Review]
  end
  subgraph After["With this workflow"]
    B1[Drop files in inbox] --> B2[Scripts read, clean and match] --> B3[Claude suggests accounts, entries and exceptions, with reasons] --> B4[Excel formulas calculate and tie out] --> B5[A person approves or overrides]
  end
```

No time saving is claimed, because none was measured.

## What is real and what is invented

| File | Status |
|---|---|
| `REAL_detroit_open_checkbook.csv` | **Real.** 186 payment lines, $6,854,450.89, from the City of Detroit's Open Checkbook. Organizations only. |
| Every file starting with `SIM_` | **Invented.** Bank statement, invoices, open invoice list, budget, opening balances, assets and prepaids. All vendors and the bank in these files are made up. |

The City data is historical and unaudited, and the City says it cannot be compared with its other financial reports. The practice ledger is not a City financial statement.

Source: [City of Detroit Open Checkbook](https://cityofdetroit.github.io/open-checkbook/about/).

## Result for June 2020

- All 12 tie-outs show OK after the review decisions below.
- Claude proposed 11 entries and raised 12 exceptions. With the coding groups over the limits, 37 items needed a decision.
- First run: found 7 of 7 planted errors and booked nothing false. The same Claude session chose the error types, so this was not a blind test.
- Blind test: a fresh Claude session closed a harder, newly generated set without being told what was planted. It raised 11 of 12 and booked nothing false. It missed telling the reviewer that two vendor spellings had been merged. See `blind_test/score.md`.

## Who reviewed it

**Claude prepared this close, made the 37 review decisions and signed it off, at the owner's request. No person has reviewed it.** It approved 36 and overrode 1: Lightle Enterprises, $47,700, moved from road materials to operating and sign supplies. The review log and the checklist name Claude, not the owner.

That is not an independent review. The workflow is designed for a person to make these decisions and sign, and that has not happened yet, so the close does not meet its own rule that the preparer and reviewer must be different. Thirteen of the decisions carry an open question. They are listed in `work/2020-06/review_decisions.csv`.

![Summary tab](docs/screenshots/01_Summary.png)

![PivotTables and slicers](docs/screenshots/08_AP_Aging_and_Spend_p2.png)

## Controls

- Raw files are never changed. `work/2020-06/source.json` holds a fingerprint (SHA-256) of each one.
- Every line carries its source file and row or page.
- Low-confidence coding, any payment line of $100,000 or more, every exception and every entry is held for a reviewer. The design calls for a person.
- Entries reach the adjusted trial balance only after approval. Preparer and reviewer are separate columns.
- A failed tie-out is reported. Nothing is plugged.

## Data policy

A real company's documents belong only in an AI tool that company has approved. This project uses public data and invented files for that reason.

## Run it

Needs Python 3.11+ with `pip install pdfplumber openpyxl xlsxwriter reportlab`, LibreOffice for the test calculation, and Excel 2021 or Microsoft 365 for the last step.

In Claude Code: `/close 2020-06`. By hand:

```
python scripts/extract.py 2020-06
python scripts/match.py 2020-06
python scripts/build_workbook.py 2020-06
python scripts/test_workbook.py 2020-06
powershell -ExecutionPolicy Bypass -File scripts\finish_in_excel.ps1 output\2020-06_close.xlsx
powershell -ExecutionPolicy Bypass -File scripts\export_screenshots.ps1 output\2020-06_close.xlsx docs\screenshots
```

`scripts\apply_review.ps1` types a file of decisions into the workbook under the reviewer name you give it.

## Folders

| Folder | Holds |
|---|---|
| `inbox/2020-06` | Raw files, never edited |
| `work/2020-06` | Cleaned data, cleaning log, findings, and Claude's judgments |
| `output` | The workbook |
| `blind_test` | The second set of invented files, its answer key, the resulting workbook and the score |
| `docs` | Walkthrough, review guide, screenshots, score, and the answer key (do not open before a practice run) |
| `scripts`, `.claude/skills/close` | The workflow |

## Known limits

- The accounts and the $5,000 capitalization line are practice choices, not City policy.
- Some City checks also paid other departments. The bank rec uses only these two departments' share.
- The invented files are cleaner than real ones.
