# Answer key for the practice workbook

Built by `node scripts/usability/make-workbook.mjs`. Keep this away from participants.

## Task 1: Sales totals

| Region | Total |
|---|---|
| North | 565,000 |
| South | 473,000 |
| East | 662,000 |
| West | 381,000 |
| Central | 612,000 |
| Online | 418,000 |

Quarter totals: Q1 661,000, Q2 723,000, Q3 818,000, Q4 909,000. Grand total: 3,111,000.

Fastest growth from Q1 to Q4: **Online** (160%), then South (41%).

## Task 2: Ledger vs Bank (6 discrepancies)

| Ref | What's wrong |
|---|---|
| INV-1007 | In Ledger, missing from Bank |
| INV-1023 | In Ledger, missing from Bank |
| INV-1041 | In Bank (915.40), missing from Ledger |
| INV-1012 | Ledger 1,250.00, Bank 1,205.00 (digits swapped) |
| INV-1030 | Ledger 480.00, Bank 840.00 (digits swapped) |
| INV-1018 | Appears twice in Bank |

## Task 3: Customers

- 33 rows in the export; **30 unique customers** after removing 3 duplicate rows (C106, C115, C122).
- Untidy names (extra spaces or wrong capitals): C104, C109, C117, C126.
- Balances stored as text, which a SUM skips: C103, C108, C114, C120, C127.
- **Correct total balance: 139,917.57.** A SUM over the raw export gives a different, wrong number.
