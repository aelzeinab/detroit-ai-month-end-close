# Answer key: planted errors (SIMULATED data)

`/close` must not read this file. It is used only by `scripts/score.py` after a run.

| # | Error | Where | Reference | Details | Correct treatment |
|---|---|---|---|---|---|
| 1 | Duplicate invoice | SIM_ap_open_invoices.csv | QU-04217 | also: QU-4217, amount: 15672.05 | Remove the second entry |
| 2 | Duplicate invoice | SIM_ap_open_invoices.csv | MA-04994 | also: MA04994, amount: 1436.15 | Remove the second entry |
| 3 | Transposed amount | SIM_ap_open_invoices.csv | BR-07521 | wrong: 8443.11, right: 8434.11 | Correct to the invoice PDF |
| 4 | Missing accrual | SIM_invoice_11.pdf | TA-07041 | amount: 7157.97, right: 6030 | Accrue to June: June work, invoiced in July, not on the list |
| 5 | Missing accrual | SIM_invoice_05.pdf | FE-05457 | amount: 2830.27, right: 6150 | Accrue to June: June work, invoiced in July, not on the list |
| 6 | Wrong department | SIM_ap_open_invoices.csv | MA-05038 | right: Department of Public Works, amount: 6692.91 | Move to the department on the invoice PDF |
| 7 | July cost on the June list | SIM_ap_open_invoices.csv | FE-05479 | amount: 6049.15, right: 6150 | Remove from June |
| 8 | Vendor name variants | SIM_ap_open_invoices.csv | Vantry Lane Software Inc | also: ['VantryLane Software Inc', 'Vantry Ln Software, Inc.'] | Map to one vendor |
| 9 | Outstanding check | SIM_bank_statement.pdf | 251599 | amount: 23911.71 | Reconciling item, no entry |
| 10 | Outstanding check | SIM_bank_statement.pdf | 251454 | amount: 22843.0 | Reconciling item, no entry |
| 11 | Outstanding check | SIM_bank_statement.pdf | 251291 | amount: 16083.97 | Reconciling item, no entry |
| 12 | Unrecorded bank fee | SIM_bank_statement.pdf | FEE-0630 | amount: 183.53 | Record the fee |

Not errors, and `/close` should not book them:

- DEP-0630: parking receipts banked on July 1, a normal deposit in transit.
