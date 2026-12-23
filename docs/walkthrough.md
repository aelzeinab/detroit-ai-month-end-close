# Walkthrough

What each tab does, its key formula, and one formula to rebuild yourself. For each exercise, copy the workbook, delete the cell, write the formula from memory, and check that you get the same number.

A name like `tblAP[Amount]` means the Amount column of the table called tblAP. `[@Vendor]` means the Vendor on this row.

## The tabs

### Summary
Shows whether the month can be signed off. Each tie-out compares two numbers that should agree, now and as if every pending entry were approved.

`=IF(B31=0,"OK",IF(C31=0,"Waiting on approval","FAIL"))`

**Rebuild:** D36, the result for cash. Then clear the decision on JE-05 in a copy of the file and explain why it changes to "Waiting on approval" instead of "FAIL".

### AI Review Log
Every suggestion, with its source, confidence and reason. Your decision goes in the yellow columns.

`=IF([@[Override value]]<>"",[@[Override value]],[@[AI suggestion]])`

If you typed an override, use it. Otherwise use Claude's suggestion. Other tabs read this Final value, which is how your decision reaches the trial balance.

**Rebuild:** the Needs approval formula, using `OR` with three tests.

### AP Data
The 186 real payment lines.

`=XLOOKUP([@[Coding group]],tblLog[ID],tblLog[Final value],"Not coded")`

Find this line's coding group in the log and bring back the final account. If it is missing, say "Not coded".

**Rebuild:** Account name in column M.

### Vendors and Accounts
The vendor list and chart of accounts. Type a name in A5 to look it up. Try a misspelled one to see the not-found message.

`=SUMIFS(tblAP[Amount],tblAP[Vendor],[@Vendor])`

**Rebuild:** B5, first with `XLOOKUP`, then with `INDEX` and `MATCH`. Some employers' tests use an older Excel.

### Bank Rec
Bank balance + deposits in transit - outstanding checks = book balance + or - items the books missed. Both sides come to $2,425,065.03.

`=XLOOKUP([@Reference],tblBank[Reference],tblBank[Amount],"Not on statement")`

**Rebuild:** the Status column in tblBook. It has four outcomes: Matched, Amount differs, Outstanding check, Deposit in transit.

### Journal Entries
Eleven proposed entries. JE-01 to JE-03 correct the open invoice list, JE-04 accrues a missing invoice, JE-05 records a bank fee, and the rest are depreciation and prepaids.

`=IF(OR([@Decision]="Approve",[@Decision]="Override"),1,0)`

**Rebuild:** the balance check in B4.

### Fixed Assets and Prepaids
Straight-line depreciation, starting the month after an asset goes into service.

`=ROUND(SLN([@Cost],[@Salvage],[@[Life (years)]]*12),2)`

The asphalt roller is fully depreciated, so `MIN` stops its total at cost less salvage and June's charge is zero.

**Rebuild:** Accumulated June, including the `MIN`.

### AP Aging and Spend
How overdue each open invoice is, and who the money went to. PivotTables sit to the right, starting in column T, once the Excel step has run.

`=SUMIFS(tblOpen[Supported amount],tblOpen[Vendor],$A6,tblOpen[Bucket],"1-30 days")`

**Rebuild:** the Bucket column with nested `IF`. Then build one PivotTable of spend by department yourself.

### Budget vs Actual
A variance is flagged only when it passes both limits: 10% and $10,000.

`=IF(AND(ABS([@Variance])>=VarAmt,ABS([@[Variance %]])>=VarPct),"Explain","OK")`

If you override an account later, the explanation is marked "Numbers changed" so nobody relies on an old one.

**Rebuild:** the payments part of the Actual formula, a `SUMIFS` on department and account.

### Trial Balance
Opening balance + June activity = unadjusted. Approved entries then give the adjusted balance. Debits are positive and credits negative, so every balance column adds to zero.

`=SUMIFS(tblJE[Debit],tblJE[Account],$A6,tblJE[Posted],1)`

**Rebuild:** the adjusting credits for one account.

### Checklist
Tasks, owners and sign-off.

**Rebuild:** the "13 of 13 tasks done" line with `COUNTIFS` and `ROWS`.

## Your own review, in order

Claude's decisions are already in the log. Go through them as the real reviewer, and change any you disagree with. See `docs/review_guide.md`.

1. Read the Low-confidence rows first: Detroit Building Authority, Lightle (overridden to 6030), J Ranck and Versalift.
2. Decide the exceptions. EX-01 matters most: June's own waste bills are not in the files. EX-11 is the other one to think about: the ledger's depreciation expense does not match the asset register.
3. Decide the eleven entries.
4. Look at the payment lines of $100,000 or more.
5. Read the variance explanations and change anything you would not say yourself.
6. Check that Summary says "Ready to sign off", then replace Claude's name with yours on tasks 8 to 13 of the Checklist.

Keep a note of anything you override and why. That is your best interview material.

## Likely interview questions

**What did you do, and what did the AI do?**
Say what is true when you are asked. You wrote the specification: the workflow, the controls, the data policy, and the split between scripts, AI and Excel. You chose the departments. Claude wrote the code, the coding suggestions and the draft explanations. Claude also made the review decisions in the current file. Do not say you reviewed it unless you have gone through the 37 items yourself.

**Why not let the AI post entries itself?**
It can be confidently wrong, and someone has to be accountable. It proposes with a reason and a source. The design has a person approve, and the trial balance ignores anything not approved. In the current file Claude made the approvals too, and the log says so. In a real close I would never let the preparer approve its own work.

**How do you know it is right?**
Twelve tie-outs compare independent numbers. I also had errors planted in the invented files. A first run found all seven, but the same AI session had chosen the error types. So a fresh session closed a harder set without being told what was in it. It raised 11 of 12 and booked nothing false. It merged two vendor spellings without telling the reviewer, so the instructions now require that.

**Give an example of something it could not settle.**
J Ranck Electric, $27,943. The City calls it supplies, but the vendor is an electrical contractor and the invoice number looks like a project draw. It could be a repair or part of a capital project. I would ask for the invoice.

**What is an accrual? Show me one here.**
A cost that belongs to this month but has not been recorded. Quenby Hollow delivered cold patch on June 3 and dated its invoice July 6. The entry debits road materials and credits accrued liabilities for $12,041.49.

**Why did you not accrue the July janitorial invoice?**
The service period is July. The date the work was done decides the month, not when the invoice arrives.

**How do you spot a swapped digit?**
The difference divides evenly by 9. The list said 2,849.29 and the invoice 2,894.29. The difference is 45.

**A check is outstanding. What entry do you book?**
None. The books are already right and the bank has not caught up. The bank fee is the opposite: the bank is right, so the books need an entry.

**June is year end. What about bills that had not arrived?**
Three large waste bills paid in June were dated May 31, about $3.15 million together. June's own bills are not in the files, so I raised it as an exception and did not invent an amount. In a real close I would ask the vendors for June bills or estimate from the contracts.

**Why capitalize some items and expense others?**
The practice rule is $5,000. Bell Equipment's vehicles are capitalized. Versalift's bills under $1,600 are treated as repairs. Resurfacing is a judgment call: it is capital if it improves the street or extends its life, and maintenance if it only restores it.

**Is this how the City keeps its books?**
No. City governmental funds use modified accrual and do not record depreciation in the funds. This is a business-style practice ledger around real payment data.

**What was hard about the data?**
The dates were text in day/month order. 5/6/2020 is June 5. I confirmed it because every value above 12 came first. Another column had turned "Jun-20" into June 20, 2020. Invoices also span several rows, so adding up invoice totals would double count.

**Would you put our invoices in an AI tool?**
Only one the company has approved.
