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
