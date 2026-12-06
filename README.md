# CaatMaster for Excel

CaatMaster's audit analytics inside Excel: a **CaatMaster** ribbon tab, a local
engine that runs the same Python code as the CaatMaster desktop app, and native
Excel results (tables and charts) that open without the add-in.

> Status: **v0.1, first working slice.** Load a table, run any of the engine's
> 140+ operations, Benford's Law with a native chart, DuckDB SQL, and
> `=CAAT.BENFORD_MAD()` worksheet functions. Windows desktop Excel (Microsoft 365,
> 2019, 2021, 2024), 32- and 64-bit.

## How it works

```
Excel ── CaatMaster-AddIn.xll (C#, Excel-DNA, .NET Framework 4.8)
           │  ribbon, dialogs, reads/writes ranges in one bulk call
           │  JSON-RPC over stdin/stdout (no network ports, no firewall prompts)
           ▼
         caatmaster-engine.exe (Python, PyInstaller)
           │  engine/caatmaster_engine_host: datasets, pipelines, Benford summary, SQL
           ▼
         vendor/caatmaster_pyside/src  (git submodule: the desktop app's core/ and services/)
```

- **One engine, two front ends.** The engine is the `core/` and `services/`
  packages of [`caatmaster_pyside`](https://github.com/onyekaugochukwu/caatmaster_pyside),
  pinned as a git submodule. Fixes made there reach Excel by updating the submodule.
- **Engine runs out of process.** A crash in a native library restarts the
  engine; Excel keeps running.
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

To install from that artifact: close Excel, unzip, run
`powershell -ExecutionPolicy Bypass -File .\install.ps1`, start Excel.
`uninstall.ps1` removes it (`-RemoveData` also deletes settings and logs).

## Known gaps (next steps)

- Code signing and the MSI installer (see `docs/INSTALLER.md`).
- Task panes (the Benford, SQL and operation dialogs are modal windows for now).
- Arrow exchange from C# for very large ranges (the engine already supports it).
- Engine bundle size: make ML/XBRL/AI optional components.
