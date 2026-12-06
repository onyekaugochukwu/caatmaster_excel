# Smoke test in Excel (about 10 minutes)

Run on a Windows machine with desktop Excel, after installing a build.
Note the build number (Actions run) and Office version/bitness at the top of your notes.

1. **Install.** Close Excel. Run `install.ps1`. Start Excel.
   - [ ] A **CaatMaster** tab appears.
   - [ ] Within ~15 s the label at the right of the tab reads **Engine: Ready**.
2. **Load.** Put a small journal in a sheet (headers in row 1: JE_ID, Date, Account, Description, Amount, Posted_By, Approved_By; 50+ rows, real dates). Click a cell in it, then **Load Selection**.
   - [ ] Message says the right number of rows and columns.
   - [ ] The **Dataset** drop-down shows it.
3. **Transform.** **Transform › Text › Uppercase** on Account.
   - [ ] A new sheet appears with the data plus the new column, as a formatted Excel table.
   - [ ] Dates show as dates, amounts with thousands separators.
4. **Benford.** **Benford**, column Amount, first digit.
   - [ ] New sheet with the digit table, MAD and verdict, and a column chart with an expected line.
   - [ ] In a spare cell, `=CAAT.BENFORD_MAD(<your Amount range>)` returns the same MAD (to 4 decimals).
5. **SQL.** **SQL**, run `SELECT Account, SUM(Amount) AS total FROM <table> GROUP BY Account`.
   - [ ] Result sheet appears.
6. **Steps.** **Applied Steps** lists the steps. **Undo Step** removes the last one.
7. **All Tests.** Open **All Tests**, run **Duplicate Detection** (or any audit test) with defaults.
   - [ ] Either a result sheet, or a clear error message (not a crash).
8. **Robustness.**
   - [ ] Task Manager: end `caatmaster-engine.exe`. Run Benford again: you get an error message, Excel stays open. Run it once more: the engine restarts and it works.
9. **Share.** **Convert CAAT Formulas to Values**, save, open on a machine without CaatMaster.
   - [ ] No `#NAME?` errors; tables and charts intact.
10. **Uninstall.** Close Excel, run `uninstall.ps1`, start Excel.
   - [ ] No CaatMaster tab, no error on startup.

If anything fails: attach `%LOCALAPPDATA%\CaatMaster\logs\addin.log` and `engine.log`.
