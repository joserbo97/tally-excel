# Benchmark (all): qwen3.8:latest (think=low)

2026-12-06 14:03 · 34 task runs · avg 61s per task · median 3.8s to first action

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
| analysis-top-region | ✅ pass | 100% | 40s | 22.9s | 2 | — |
| analysis-category-average | ✅ pass | 100% | 25s | 3.4s | 3 | — |
| analysis-find-errors | ❌ fail | 80% | 14s | 4.2s | 2 | explains Chai missing from Prices |
| analysis-fastest-growth | ✅ pass | 100% | 16s | 3.3s | 2 | — |
| formulas-totals | ✅ pass | 100% | 45s | 2.9s | 6 | — |
| formulas-growth-percent | ✅ pass | 100% | 17s | 2.7s | 4 | — |
| formulas-lookup | ✅ pass | 100% | 29s | 2.5s | 5 | — |
| formulas-sumifs-summary | ✅ pass | 100% | 35s | 3s | 6 | — |
| formulas-commission-tiers | ✅ pass | 100% | 25s | 3.7s | 4 | — |
| fix-div0 | ✅ pass | 100% | 22s | 3.2s | 3 | — |
| fix-sum-range | ✅ pass | 100% | 15s | 2.9s | 3 | — |
| fix-hardcoded-totals | ✅ pass | 100% | 20s | 2.9s | 3 | — |
| clean-split-names | ✅ pass | 100% | 36s | 3s | 5 | — |
| clean-text-numbers | ✅ pass | 100% | 62s | 3.4s | 7 | — |
| clean-dedupe | ✅ pass | 100% | 67s | 3.2s | 3 | — |
| clean-sort | ✅ pass | 100% | 14s | 3.4s | 4 | — |
| clean-standardize | ✅ pass | 100% | 22s | 3.5s | 3 | — |
| model-loan | ✅ pass | 100% | 38s | 13.4s | 3 | — |
| model-projection | ✅ pass | 100% | 68s | 29.4s | 3 | — |
| model-breakeven | ✅ pass | 100% | 40s | 16.3s | 3 | — |
| visual-table-chart | ✅ pass | 100% | 233s | 4.4s | 14 | — |
| visual-format | ✅ pass | 100% | 24s | 3.8s | 3 | — |
| file-csv-import | ✅ pass | 100% | 42s | 13.2s | 4 | — |
| file-pdf-invoice | ✅ pass | 100% | 36s | 6.7s | 4 | — |
| file-pptx-chart | ✅ pass | 100% | 44s | 11.7s | 4 | — |
| file-word-table | ✅ pass | 100% | 51s | 8.8s | 4 | — |
| multisheet-quarter | ✅ pass | 100% | 52s | 5.9s | 5 | — |
| hard-amortization-schedule | ✅ pass | 100% | 282s | 49.3s | 15 | — |
| hard-month-category-grid | ✅ pass | 100% | 179s | 4.1s | 7 | — |
| hard-reconciliation | ✅ pass | 100% | 40s | 11.2s | 4 | — |
| hard-npv-irr | ✅ pass | 100% | 81s | 3.8s | 4 | — |
| hard-scenario-switch | ✅ pass | 100% | 105s | 51.5s | 3 | — |
| hard-large-data-question | ✅ pass | 100% | 143s | 3.4s | 7 | — |
| hard-messy-bolivian-data | ✅ pass | 100% | 103s | 3.9s | 4 | — |
