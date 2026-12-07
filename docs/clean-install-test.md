# Clean-account install test

Goal: install Tally the way a new user would, and write down every place you get stuck. About 30–60 minutes, most of it the 17 GB model download.

## Before you start

- Create a new **administrator** account: System Settings → Users & Groups → Add User. Administrator, because the installer asks for a password to trust the localhost certificate.
- Expect two things that come from sharing this Mac rather than from a fresh one:
  - **Homebrew** in `/opt/homebrew` belongs to your main account, so `brew install` may fail with a permission error in the new account. If it does, write down the message and stop there: that's a finding, since shared Macs have the same problem. Don't change Homebrew's ownership to get past it.
  - **The model** is stored per account (`~/.ollama`), so the new account downloads 17 GB again. Delete the account afterwards to get the space back.
- **Log out of your main account before you start** (Apple menu → Log Out; don't use fast user switching). While it's logged in, its Ollama and Tally server keep answering on this Mac, so the installer in the new account would find a model and a server that aren't its own and report success without setting them up.
- Git, Node and Ollama are already installed for the whole Mac through your Homebrew, so this test won't exercise those installs. It tests the model download, the certificate, the Excel registration and the background server.
- Sign in to Microsoft 365 in Excel in the new account.

## Steps

Time each step and note anything unclear, even if you worked it out.

1. In Terminal, run the dry run and save what it says:
   ```bash
   curl -fsSL https://raw.githubusercontent.com/joserbo97/tally-excel/main/install.sh | bash -s -- --check
   ```
   With your main account logged out, expect the model, Tally files, certificate, Excel registration and background server all listed as "will be set up". If the model or the server shows "already done", the main account is still logged in.
2. Run the install:
   ```bash
   curl -fsSL https://raw.githubusercontent.com/joserbo97/tally-excel/main/install.sh | bash
   ```
3. Quit Excel completely (⌘Q) and open it again. Find **Tally** at the right end of the Home tab.
4. Open a new workbook, type a few numbers, and ask Tally: "Add a total row below these numbers." Check that it writes a SUM and that **Undo** reverts it.
5. Log out and back in. Open Excel and check that Tally still loads (the server should start at login).
6. Run `~/tally-excel/uninstall.sh` and check that Tally is gone from Excel after a restart.

## What to record

| Step | Minutes | Worked? | Where you hesitated or what the message said |
|---|---|---|---|
| 1. Dry run | | | |
| 2. Install | | | |
| 3. Button appears | | | |
| 4. First task + Undo | | | |
| 5. After logging in again | | | |
| 6. Uninstall | | | |

Bring the table back and I'll turn each problem into a fix.
