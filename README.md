# Noble REP Payment Sheet 2026

Passcode-locked GitHub Pages site for Noble Windows and Doors REP payments.

- Live: https://kellynoble26.github.io/noble-rep-payments/
- Source of truth: OneDrive Documents / `Noble_WD_REP_Payment_Sheet_2026.xlsx`
- Only the encrypted `index.html` is published. The plaintext workbook and HTML stay off this branch tip used for Pages.

Refresh from `/workspace/rep-web/refresh.sh` (requires `FIELD_LEDGER_PASSCODE`; never commit the passcode).

Monies received (GC and WD together) is `received.html`, linked from the passcode screen. Rebuild it with `tools/build_monies_received.py`. The same `FIELD_LEDGER_PASSCODE` seals the page; the script never prints or stores the passcode. Pages uploads `received.html` only after that seal. An unlocked file on a review branch is omitted from the Pages artifact.

The office PC can refresh that sealed page every two hours. The installer and the setup steps are in `tools/install_cash_flow_task.ps1`. Run it on NobleOfficeMgr. It does not contain the passcode. That updater reads payment mail from classic Outlook for both `mgr@noblegcllc.com` and `mgr@noblewandd.com`. It does not use Gmail OAuth. `--check` needs classic Outlook, `Monies_Received_2026.xlsx`, and `FIELD_LEDGER_PASSCODE`.

Rep assignments come from `data/rep-customer-map.csv` and from a `Rep: Name (code)` marker in the workbook Subject. On the sealed page, Kelly or Nick can change a rep, which updates the totals immediately. **Save rep changes** writes `rep-overrides.json`. Put that file in OneDrive `Documents\Cash Flow Carnival`. The office updater then writes the assignment into `Monies_Received_2026.xlsx` and republishes the sealed page. The page never holds the passcode, a GitHub token, or a mailbox password. The office PC must be on, signed in, and syncing OneDrive.
