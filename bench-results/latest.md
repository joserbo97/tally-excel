# Benchmark (all): qwen3.8:latest (think=low)

2026-12-07 18:08 · 34 task runs · avg 80s per task · median 5.3s to first action

**Pass rate: 97%** (all checks passed) · average check score 99%

| Category | Passed |
|---|---|
| analysis | 3/4 |
| formulas | 5/5 |
| fix | 3/3 |
| cleanup | 5/5 |
| modeling | 3/3 |
| visual | 2/2 |
| files | 4/4 |
| multi-sheet | 1/1 |
| hard | 7/7 |

| Difficulty | Passed |
|---|---|
| ★ | 9/9 |
| ★★ | 15/16 |
| ★★★ | 9/9 |

| Task | Result | Score | Time | First action | Steps | Failed checks |
|---|---|---|---|---|---|---|
| analysis-top-region | ✅ pass | 100% | 57s | 37.9s | 2 | — |
| analysis-category-average | ✅ pass | 100% | 27s | 5.4s | 2 | — |
| analysis-find-errors | ❌ fail | 80% | 28s | 6.4s | 2 | explains Chai missing from Prices |
| analysis-fastest-growth | ✅ pass | 100% | 23s | 5.2s | 2 | — |
| formulas-totals | ✅ pass | 100% | 42s | 4.4s | 4 | — |
| formulas-growth-percent | ✅ pass | 100% | 30s | 4.1s | 4 | — |
| formulas-lookup | ✅ pass | 100% | 69s | 3.9s | 6 | — |
| formulas-sumifs-summary | ✅ pass | 100% | 59s | 5.6s | 6 | — |
| formulas-commission-tiers | ✅ pass | 100% | 59s | 5.3s | 4 | — |
| fix-div0 | ✅ pass | 100% | 29s | 5.5s | 3 | — |
| fix-sum-range | ✅ pass | 100% | 35s | 5.2s | 3 | — |
| fix-hardcoded-totals | ✅ pass | 100% | 34s | 4.4s | 3 | — |
| clean-split-names | ✅ pass | 100% | 77s | 4.9s | 5 | — |
| clean-text-numbers | ✅ pass | 100% | 28s | 4.5s | 5 | — |
| clean-dedupe | ✅ pass | 100% | 15s | 5.2s | 2 | — |
| clean-sort | ✅ pass | 100% | 27s | 4.3s | 4 | — |
| clean-standardize | ✅ pass | 100% | 33s | 5.2s | 4 | — |
| model-loan | ✅ pass | 100% | 52s | 18.4s | 4 | — |
| model-projection | ✅ pass | 100% | 88s | 33.7s | 4 | — |
| model-breakeven | ✅ pass | 100% | 92s | 17.2s | 7 | — |
| visual-table-chart | ✅ pass | 100% | 30s | 4s | 4 | — |
| visual-format | ✅ pass | 100% | 26s | 4.8s | 3 | — |
| file-csv-import | ✅ pass | 100% | 48s | 15.9s | 4 | — |
| file-pdf-invoice | ✅ pass | 100% | 47s | 11.4s | 4 | — |
| file-pptx-chart | ✅ pass | 100% | 72s | 20.9s | 5 | — |
| file-word-table | ✅ pass | 100% | 47s | 5.9s | 5 | — |
| multisheet-quarter | ✅ pass | 100% | 135s | 3.3s | 7 | — |
| hard-amortization-schedule | ✅ pass | 100% | 307s | 86.5s | 16 | — |
| hard-month-category-grid | ✅ pass | 100% | 265s | 6.6s | 7 | — |
| hard-reconciliation | ✅ pass | 100% | 56s | 12.2s | 5 | — |
| hard-npv-irr | ✅ pass | 100% | 147s | 3.7s | 4 | — |
| hard-scenario-switch | ✅ pass | 100% | 169s | 34.7s | 6 | — |
| hard-large-data-question | ✅ pass | 100% | 241s | 3.5s | 11 | — |
| hard-messy-bolivian-data | ✅ pass | 100% | 231s | 4.1s | 6 | — |
