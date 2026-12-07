# Usability sessions: plan

Five 45-minute sessions to find out whether people who work in Excel every week can get real work done with Tally, and whether they trust what it does.

## What we want to learn

1. **First use:** can someone get a useful result in the first five minutes, with no instructions?
2. **Trust:** do they check Tally's changes before relying on them, and do they find the tool cards and **Undo cell changes**?
3. **Speed:** is 30–90 seconds per task acceptable? At what wait do they give up or start doing it by hand?
4. **Fit:** what would they hand to Tally every week, and what would they never hand to it?

## Files

| File | Use |
|---|---|
| [practice-workbook.xlsx](practice-workbook.xlsx) | The workbook participants use: Sales, Ledger, Bank, Customers. It has planted problems. |
| [answer-key.md](answer-key.md) | The right answers, for you only. |
| [session-script.md](session-script.md) | What to say and do, minute by minute. |
| [note-sheet.md](note-sheet.md) | One copy per session, then the summary table after all five. |

To rebuild the workbook and answer key: `node scripts/usability/make-workbook.mjs`.

## Who to recruit

Five people who, **every week**, do at least one of these in Excel: reconcile two lists, clean exported data, or build or update a model. Aim for a mix:

- 2 who reconcile (bookkeeper, accounts payable, finance operations);
- 2 who clean or report on exported data (analyst, operations, sales operations);
- 1 who builds models (financial analyst, founder, consultant).

Avoid close friends who will be kind, and anyone who writes code for a living. Comfort with AI tools doesn't matter; a mix is better.

### Screener (ask before booking)

1. How many hours a week are you in Excel? *(need 3 or more)*
2. What did you last do in Excel that took over 30 minutes? *(need a concrete answer: reconcile, clean, model, report)*
3. Do you write code or macros? *(prefer no, or "a little")*
4. Have you used an AI assistant inside a spreadsheet? *(any answer is fine; note it)*

### Invitation (edit to taste)

> I'm testing an Excel assistant I built that runs entirely on the computer, with nothing sent to the cloud. I'm looking for people who use Excel every week to try it for 45 minutes while I watch and take notes. I'm testing the tool, not you, and there are no wrong answers. You'd use a practice workbook on my Mac, in person or over a video call. Would you be up for it this week or next?

Decide on a thank-you (a gift card or a coffee) before you send it.

## Setup

Tally needs a Mac with Apple silicon and 32 GB of memory, so sessions run on **your Mac**:

- **In person:** the participant sits at your Mac.
- **Remote:** a video call where you share your screen and give them remote control (Zoom and Google Meet both allow it). Typing lag makes this worse than in person; use it only if you must.

Before each session:

- [ ] Mac on power, lid open, other heavy apps closed (the model is about 20% slower when the Mac is busy).
- [ ] Open a **fresh copy** of `practice-workbook.xlsx` (copy it first; never reuse a workbook from an earlier session).
- [ ] Open Tally and send "hello" once, so the model is loaded and the first real request isn't slow.
- [ ] Start a new chat so the panel is empty.
- [ ] Settings at their defaults (Thinking: Low; Ask before: deleting, clearing or custom code).
- [ ] Screen and audio recording ready, and ask for permission before you start it.
- [ ] A stopwatch and a printed [note sheet](note-sheet.md).

## Schedule

Run **one pilot session first** with anyone available, to check the script and timing. Fix what's unclear, then run the five. Spread them over at least three days, so you can fix a blocking problem between sessions instead of watching it five times.

After the fifth, fill in the summary table in the note sheet and bring it back: every problem seen by two or more people becomes a fix.
