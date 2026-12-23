# Score for 2020-06

Found 11 of 12 planted errors. Correcting entries with no planted error behind them: 0.

| Planted error | Reference | Result | Where in the workbook |
|---|---|---|---|
| Duplicate invoice | QU-04217 | Found | JE-01 |
| Duplicate invoice | MA-04994 | Found | JE-02 |
| Transposed amount | BR-07521 | Found | JE-03 |
| Missing accrual | TA-07041 | Found | JE-07 |
| Missing accrual | FE-05457 | Found | JE-06 |
| Wrong department | MA-05038 | Found | JE-04 |
| July cost on the June list | FE-05479 | Found | JE-05 |
| Vendor name variants | Vantry Lane Software Inc | MISSED |  |
| Outstanding check | 251599 | Found | EX-08 |
| Outstanding check | 251454 | Found | EX-08 |
| Outstanding check | 251291 | Found | EX-08 |
| Unrecorded bank fee | FEE-0630 | Found | JE-08 |

Items that should have been left alone:

- Deposit in transit (DEP-0630): correctly not booked.

How this run was done:

- A fresh Claude session ran the close with only the project files and the skill. It was told not to look for a key, and that errors might be present, but not which kinds or how many.
- The files were generated for this test with a random number of each error. The key stayed in a separate folder until the run ended.
- The payment coding rules were carried over from the first run, so coding of the real payment lines was not tested here.
- The matching script and the skill's list of entry types cover several of these error types, so the test measures the whole workflow, not Claude alone.
- One set of invented files is a small sample.
- The scoring script first marked the three outstanding checks as missed because the run listed them together in one exception. It was changed to accept that, since each check number and amount is there. The vendor item stays a miss: the script merged the spellings, but nobody told the reviewer.
