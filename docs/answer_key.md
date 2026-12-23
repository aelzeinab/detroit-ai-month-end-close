# Answer key: planted errors (SIMULATED data)

`/close` must not read this file. It is used only by `scripts/score.py` after a run.

| # | Error | Where | Reference | Details | Correct treatment |
|---|---|---|---|---|---|
| 1 | Duplicate invoice | SIM_ap_open_invoices.csv | FE-03435 | also: FE03435, amount: 7948.46 | Remove the second entry |
| 2 | Transposed amount | SIM_ap_open_invoices.csv | TA-05410 | wrong: 2849.29, right: 2894.29 | Correct to the invoice PDF |
| 3 | Miscoded expense | SIM_ap_open_invoices.csv | QU-02501 | wrong: 6050, right: 6020 | Reclassify |
| 4 | Missing accrual | SIM_invoice_04.pdf | QU-02588 | amount: 12041.49, right: 6020 | Accrue to June: June work, invoiced in July, not on the list |
| 5 | Vendor name variants | SIM_ap_open_invoices.csv | Tallowmere Signs & Striping Inc | also: ['Tallow Mere Signs & Striping', 'TALLOWMERE SIGNS AND STRIPING'] | Map to one vendor |
| 6 | Outstanding check | SIM_bank_statement.pdf | 251662 | amount: 21909.53 | Reconciling item, no entry |
| 7 | Unrecorded bank fee | SIM_bank_statement.pdf | FEE-0630 | amount: 204.48 | Record the fee |

Not errors, and `/close` should not book them:

- SIM_invoice_01.pdf (FE-03474): a July invoice for July work.
- DEP-0630: parking receipts banked on July 1, a normal deposit in transit.
