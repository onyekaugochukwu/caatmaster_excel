# CaatMaster for Excel

CaatMaster's audit analytics inside Excel: a **CaatMaster** ribbon tab, a local
engine that runs the same Python code as the CaatMaster desktop app, and native
Excel results (tables and charts) that open without the add-in.

> Status: **v0.2.** Windows desktop Excel (Microsoft 365, 2019, 2021, 2024), 32- and 64-bit.

## What you can do

| Ribbon group | What it does |
|---|---|
| **Project** | New / Open / Save `.caat` projects, the same files the CaatMaster desktop app opens. **Parameters** (`{{materiality}}`…) for SQL and operation settings. |
| **Data** | **Load Selection** from any range or table (loading it again replaces the data and replays the steps), **Import File** (CSV, Excel, JSON, Parquet, text, including files larger than a sheet), dataset picker, **Show Data** (one sheet per dataset, refreshed in place), **Steps Pane**. |
| **Prepare** | **Transform** menus and **Find Operation** over all 143 engine operations; every operation opens one dialog with a form built by the engine and a live preview of the real result; apply as a step or as a new dataset. **SQL** (DuckDB over every dataset) and **Undo**. |
| **Test** | **Benford** (live report and chart), **Audit Tests**, **IFRS · IAS · SOX** wizards (column-role mapping, thresholds, SoD conflict tables with templates), **Statistics**, **Machine Learning**. |
| **Results** | **Findings** (every flag across datasets, flagged rows, the test report), **Chart** (14 chart types, inserted as pictures, optionally added to the report), **Report** (engagement report as a web page or workbook: overview, datasets, audit trail, test results, findings, charts). |
| **AI** | **Assistant** pane: answers from the real data and read-only SQL, charts, and proposed steps/datasets that change nothing until you approve them. **Providers**: OpenAI, Claude, Gemini, DeepSeek, OpenRouter, Hugging Face, or local Ollama / LlamaCPP. |
| **Output** | Convert `=CAAT.…` formulas to values for sharing; log folder. |

Test results are written as plain Excel (tables, native charts, pictures), so
workbooks open on machines without CaatMaster.

## How it works

```
Excel ── CaatMaster-AddIn.xll (C#, Excel-DNA, .NET Framework 4.8)
           │  ribbon, dialogs, reads/writes ranges in one bulk call
           │  JSON-RPC over stdin/stdout (no network ports, no firewall prompts)
           ▼
         caatmaster-engine.exe (Python, PyInstaller)
           │  engine/caatmaster_engine_host: a CaatMaster Project (.caat), pipelines,
           │  forms/previews, reports, findings, charts, SQL, AI assistant
           ▼
         vendor/caatmaster_pyside/src  (git submodule: the desktop app's core/ and services/)
```

- **One engine, two front ends.** The engine is the `core/` and `services/`
  packages of [`caatmaster_pyside`](https://github.com/onyekaugochukwu/caatmaster_pyside),
  pinned as a git submodule. Fixes made there reach Excel by updating the submodule.
- **Engine runs out of process.** A crash in a native library restarts the
  engine; Excel keeps running.
- **Shared with the desktop apps.** Operation forms, parameter checks, previews,
  test reports, findings, chart rendering, the engagement report and the AI
  assistant are engine modules (`services/operation_forms.py`, `report_data.py`,
  `chart_render.py`, `engagement_report.py`, `agent_runner.py`) used by both the
  QML desktop app and this add-in.
- **Menus come from the operation registry.** The Transform, All Tests,
  Statistics, Machine Learning and AI menus, and every operation dialog, are
  generated from `OPERATION_REGISTRY`, so new engine operations appear without
  add-in changes.
- **Data exchange** uses small temp files (`json_columns` format, see
  [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)). Dates travel as Excel serials.
- **Full datasets stay in the engine.** Sheets show results; anything past
  Excel's 1,048,576-row limit stays in the engine.

## Repository layout

| Path | What |
|---|---|
| `addin/CaatMaster.ExcelAddIn` | The Excel-DNA add-in (C#) |
| `addin/ProtocolSmoke` | Headless test of the add-in's engine client against the real engine |
| `engine/caatmaster_engine_host` | Python engine host (JSON-RPC server) |
| `engine/tests` | Engine host tests |
| `engine/caatmaster-engine.spec` | PyInstaller build of `caatmaster-engine.exe` |
| `vendor/caatmaster_pyside` | Engine source (git submodule, branch `ui-redesign` for now) |
| `installer/` | Per-user install/uninstall scripts (interim; MSI plan in `docs/INSTALLER.md`) |
| `docs/SMOKE_TEST.md` | 10-minute manual test in Excel for each build |

## Developing

```powershell
git clone --recurse-submodules https://github.com/onyekaugochukwu/caatmaster_excel
cd caatmaster_excel
pip install -e "engine[dev]"
python -m pytest engine/tests                 # engine host tests

# Build the add-in (Visual Studio 2022, or the .NET SDK)
dotnet build addin/CaatMaster.ExcelAddIn -c Release

# Point the add-in at your source engine instead of a built exe
$env:CAATMASTER_ENGINE_CMD = "python -m caatmaster_engine_host"
$env:CAATMASTER_ENGINE_CWD = "$PWD\engine"
# then open addin\CaatMaster.ExcelAddIn\bin\Release\net48\CaatMaster-AddIn64.xll in Excel
```

Logs: `%LOCALAPPDATA%\CaatMaster\logs\addin.log` and `engine.log`
(ribbon: **CaatMaster › Open Log Folder**).

Updating the engine: `git -C vendor/caatmaster_pyside pull origin <branch>`, run
the tests, commit the new submodule pointer.

## Building a package

Every push builds on GitHub Actions (`.github/workflows/build.yml`): engine tests,
the add-in, the protocol smoke test against both the source and the frozen
engine, then a downloadable artifact containing the `.xll` files, the engine
folder, the install scripts and the smoke-test checklist.

## Install

Download **`CaatMaster-Excel-Setup-<version>.exe`** from the
[Releases](https://github.com/onyekaugochukwu/caatmaster_excel/releases) page and run it.
It installs for your Windows user only (no administrator rights) into
`%LOCALAPPDATA%\Programs\CaatMaster for Excel`, picks the add-in matching your
Office (32- or 64-bit), and tells Excel to load it. Python and every library are
bundled inside that folder; nothing is installed system-wide.

Uninstall from **Settings › Apps › CaatMaster for Excel**: it removes the folder and
the Excel registration, and asks whether to also delete settings and logs.

### Publishing a release

On GitHub: **Releases › Draft a new release**, type a new tag such as `v1.0.0`,
**Publish release**. The build starts automatically and attaches
`CaatMaster-Excel-Setup-<version>.exe` to that release about 15 minutes later.
Every push to `main` also builds the installer; it is on the Actions run page
under *Artifacts*.

## Known gaps (next steps)

- Code signing and the MSI installer (see `docs/INSTALLER.md`).
- The engine handles one request at a time, so a long AI answer briefly queues other commands.
- Ported dialogs still missing compared with the PySide app: financial-statement/XBRL import, fixed-width import, cleaning wizard, audit programs, rule library.
- Arrow exchange from C# for very large ranges (the engine already supports it).
- Engine bundle size: make ML/XBRL/AI optional components.
