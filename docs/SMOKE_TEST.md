# Smoke test in Excel (about 20 minutes)

Run on a Windows machine with desktop Excel, after installing a build.
Note the build number (Actions run) and Office version/bitness at the top of your notes.

1. **Install.** Close Excel. Run `install.ps1`. Start Excel.
   - [ ] A **CaatMaster** tab appears, grouped Project · Data · Prepare · Test · Results · AI · Output.
   - [ ] Within ~15 s the label at the right of the tab reads **Engine: Ready**.
2. **Project.** **New** → name "Smoke test", client anything → Create.
   - [ ] The status label shows the project name.
3. **Load.** Put a small journal in a sheet (headers in row 1: JE_ID, Date, Account, Description, Amount, Posted_By, Approved_By; 50+ rows, real dates). Click a cell in it, then **Load Selection**.
   - [ ] The **Steps Pane** opens on the right showing the dataset and a *Source* step.
4. **Transform with live preview.** **Transform › Text › Uppercase**.
   - [ ] The dialog shows the form on the left and a live preview on the right; the new column is tinted.
   - [ ] **Apply as step 1** writes the dataset to its own sheet (a formatted Excel table). Running another step refreshes the same sheet instead of adding a new one.
5. **Benford.** **Benford**, pick Amount.
   - [ ] The preview shows a **Report** tab with the verdict, figures and the digit chart while you choose.
   - [ ] After Apply, the report opens; **Write to sheet** gives a sheet with the verdict, figures, tables and a native column chart with the expected line.
6. **Wizard.** **IFRS · IAS · SOX › SOX SoD Analysis…** on any table with a user and a role column: click the *Procure to pay* template.
   - [ ] Conflict rows fill in; the preview updates or shows a clear message.
7. **Steps pane.** Hover a step: **Turn off**, **Up**, **Down**, **Delete**, **Report**.
   - [ ] Each one updates the dataset sheet; turned-off steps show struck through.
8. **Findings.** Run **Audit Tests › Audit Outlier Detection** on Amount, then **Findings**.
   - [ ] The outlier flag is listed; **Show flagged rows** writes just those rows.
9. **SQL and parameters.** **Parameters** → add `threshold = 100000`. **SQL**: `SELECT * FROM <table> WHERE Amount > {{threshold}}`.
   - [ ] The result becomes a dataset with its own sheet.
10. **Chart.** **Chart** → Bar, Account / Amount.
    - [ ] The preview renders; **Insert and add to report** places a picture at the active cell.
11. **Report.** **Report** → Web page.
    - [ ] The browser opens the report with overview, audit trail, the Benford chart, findings and the chart.
12. **Save and reopen.** **Save** as `smoke.caat`. Close Excel, start it, **Open** `smoke.caat`.
    - [ ] Datasets and steps come back; **Show Data** rewrites a dataset. The same file opens in the CaatMaster desktop app.
13. **Reload from Excel.** Edit a few amounts in the original range, select it, **Load Selection**, choose **Yes** (replace).
    - [ ] Steps replay on the new data and the dataset sheet updates.
14. **Assistant.** **Providers** → set up a provider (or Ollama). **Assistant** → "Summarise the active dataset", then "Filter to amounts over 1,000,000".
    - [ ] The answer quotes real figures; the filter comes back as a proposed step; **Review & apply** opens the normal operation dialog pre-filled.
15. **Robustness.**
    - [ ] Task Manager: end `caatmaster-engine.exe`. Run any operation: you get an error message, Excel stays open. Run it again: the engine restarts (reopen the project to continue).
16. **Share.** **Convert CAAT Formulas to Values**, save, open on a machine without CaatMaster.
    - [ ] No `#NAME?` errors; tables, charts and pictures intact.
17. **Uninstall.** Close Excel, run `uninstall.ps1`, start Excel.
    - [ ] No CaatMaster tab, no error on startup.

If anything fails: attach `%LOCALAPPDATA%\CaatMaster\logs\addin.log` and `engine.log`.
