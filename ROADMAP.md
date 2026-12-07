# Roadmap

Where Tally stands (2026-12-07) and what would make it better, most important first.

| Area | Now | Goal |
|---|---|---|
| Evidence | no outside users yet; the session kit is ready in `docs/usability` | 5 usability sessions done |
| Install | one line, with a `--check` preview; untested on a fresh Mac | tested on a clean macOS account |
| Reach | Mac with Apple silicon and 32 GB only | Windows, and a smaller model for 16–24 GB Macs |
| Speed | about 4–5 s to the first action; everyday tasks about a minute; hard tasks 3–4 minutes on average, up to 8 | quick answers for quick questions; hard tasks under 2 minutes |
| Accuracy | every hard task passed 3 of 3 in one run (21 of 21, 2026-12-07); 33 of 34 in each of the last two full runs | keep it there as tools change |

## 1. Reconciliation (done)

Prompt rules and a thinking cap didn't help, because the model still compared rows in its head or built dozens of helper formulas one call at a time. Tally now has a `compare_lists` tool that does the matching in code in one step. It writes a report sheet listing missing keys, value differences and duplicates, with live links to the matched amounts, so the model only has to choose the two lists and explain the result.

- Tests: `scripts/test-compare.mjs`, plus a reference solution in `npm run bench:selftest`.
- Benchmark (2026-11-22): **3 of 3 in 18–63 s**, down from 1 of 5 clean runs that took up to 12 minutes. In an earlier round, 2 of 3 runs guessed the bank range was as long as the ledger's (`Bank!A1:C61`) and missed its last row, so the tool now extends a range when the list continues below it, and says so.
- The core suite ran once afterwards: 26 of 27. The one failure, `formulas-totals`, summed the wrong rows for one total (601,000 instead of 661,000) and didn't use the new tool.

## 2. Installer (hardened; a clean-account test is still to do)

- `--check` now also works on a Mac without Homebrew, and `docs/clean-install-test.md` is the checklist for the clean-account test.
- `curl | bash` now runs only after the whole script has downloaded, and no command can swallow the rest of it from stdin.
- Homebrew is found even when a fresh install isn't on `PATH` yet.
- `--check` lists what the install would set up, so a new user sees the steps, including the password prompt, before anything changes.
- **To do:** run the installer on a new macOS user account (System Settings → Users & Groups → Add User), from a Mac without Homebrew, Node or Ollama.

## 3. Usability sessions

Five 45-minute sessions with people who reconcile, clean or model data in Excel every week. Watch for: whether they trust a change without checking it, whether they find the Changed list and Undo, and what they'd never hand to it.

- **Ready (2026-12-07):** `docs/usability` has the plan, a session script, a note sheet, a practice workbook with planted problems and its answer key.
- **Piloted through the model:** the four session tasks run with `--suite usability`. The first two runs got the totals task wrong once (it skipped the last region), which led to the `coverage_warning` below; after it, totals were right 6 of 6, reconciliation found all six discrepancies both times, and clean-and-total was right 5 of 5.
- **To do:** one pilot session with a person, then the five.

## 4. Windows

Office.js and Ollama both run on Windows, so the panel and agent should carry over. The work is in the installer:

- a PowerShell installer;
- the localhost certificate in the Windows certificate store;
- sideloading through a shared-folder catalog or the registry;
- a scheduled task in place of the LaunchAgent.

Needs a Windows machine with 32 GB of RAM and a GPU for testing.

## 5. Speed

- **Measured (2026-11-22):** the benchmark now records the time to the first action and how much the model thinks. Median time to the first action is 5.3 s, and the average task takes 51 s.
- **Tried:** skipping thinking on the first step (`quickFirstStep`, `--quick-first` in the benchmark). It produced 40% less thinking text, 45 s per task and 4.4 s to the first action, with the same pass rate. That's a single run each, so it's still off by default. Turn it on once a repeat run confirms it.
- **Since then (2026-12-06):** `--quick-first` was tried on the hard suite and didn't fix the task it was meant to help; its everyday-task comparison was cut off, so it is still unproven and off by default.
- **Clean-up (2026-12-07):** cleaning a list took 214–259 s because the model retyped every cell. The `clean_data` tool does it in one step: 106–162 s, and the everyday clean tasks pass 10 of 10.
- **Charts:** `create_chart` now reports the series and axis labels it produced, so the model no longer rebuilds a chart to check its orientation: 233 s down to 30–69 s.
- The Mac generates about 25 tokens a second when idle and 16–20 when other work shares it, so timings from different runs are only roughly comparable.
- Quick questions are not slow because of thinking: the 4 analysis tasks took 32 s on average either way. The time goes into reading the sheet and writing the answer.
- Keep a smaller model option for 16–24 GB Macs, labeled with its benchmark score.

## Fixed in December 2026

Each of these was a slip seen in a benchmark or pilot run. `write_range` now returns a warning that names the cells and the fix, and the model is told to act on it before answering.

- **Fill-down without `$`.** The amortization task filled a formula down while its input cell drifted (B1, B2, B3…). `fill_warning` names the reference and the `B$1` fix; the task then passed 3 of 3.
- **A total row sent in the same block as a Total column**, so it landed to the right of the table. `shape_warning` says where the last row went; the totals task then passed 5 of 5.
- **Per-row formulas that stop above the last data row.** `coverage_warning` names the rows missed and the `fill_down_to_row` to use; totals then passed 6 of 6.
- **Reconciliation links after a sort.** `compare_lists` flags rows that moved.
- **Text numbers that stayed in Text format after a clean-up**, so real numbers looked unconverted. Found in the real Excel check; converted cells now take the column's number format.

**Real Excel check (2026-12-07):** in Excel itself, `clean_data` asked before removing rows and Undo restored the list; the three warnings above fired with the right cells; the chart reported the right series and labels.

**Full benchmark (2026-12-07):** 33 of 34 tasks, all 7 hard tasks included. The one marked failed, `analysis-find-errors`, gave the right answer ("the Prices sheet has no Chai row") in words the checker didn't accept; the checker now accepts them, so that answer would score 34 of 34. The Mac was busy with other work during the run (about 21 tokens a second), so the 80 s average is slower than the 61 s of 2026-12-06; the slowest tasks were the amortization schedule (307 s) and the month-by-category grid (265 s).

**Hard suite, three times (2026-12-07):** 21 of 21, the first run in which every hard task passed 3 of 3. It was slow: 211 s per task on average at about 18 tokens a second (the Mac wasn't idle), from 41 s for a reconciliation to 473 s for the month-by-category grid. Speed on hard tasks is now the weakest measured result.

## Fixed on 2026-11-22

- **A total written over the last data row.** `formulas-totals` once put its Total row on top of the Andes row. `write_range` now reports every non-empty cell it replaces (`replaced_cells`, with the old content), and the panel shows it under the tool card.
- **A "Total" label above its sum, in the same column.** `clean-text-numbers` once wrote "Total" in B8 and the SUM in B9, then told the user A8/B8. `write_range` now returns a `layout_warning` with the fix. A "Total" column header above per-row formulas isn't flagged.
- **An unreadable tool call ended the turn.** Ollama rejected a malformed call ("XML syntax error…") after the work was done, and the run crashed. The agent now asks the model to repeat the call, up to 2 times.
- After these fixes, the three affected tasks passed 9 of 9 runs.

## Known weaknesses

- The label-in-the-wrong-column slip is now flagged, but not yet seen fixed by the model in a run where it happened (in the 9 re-runs, the model didn't make the slip).
- The stand-in workbook has no cell formats on screen, so display problems (like the Text-format one above) only show in real Excel. Check new tools there once.
- The stand-in workbook can't evaluate spill references (`A2#`), so tasks that use them score pessimistically.
