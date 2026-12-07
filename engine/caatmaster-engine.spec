# PyInstaller spec: builds dist/caatmaster-engine/caatmaster-engine.exe (folder build,
# which starts much faster than a single-file build).
#   cd engine && pyinstaller caatmaster-engine.spec
import os
from PyInstaller.utils.hooks import collect_submodules, collect_data_files

import sys
ENGINE_SRC = os.path.abspath(os.path.join(SPECPATH, "..", "vendor", "caatmaster_pyside", "src"))
sys.path[:0] = [SPECPATH, ENGINE_SRC, os.path.dirname(ENGINE_SRC)]

hidden = (
    collect_submodules("core", filter=lambda m: True)
    + collect_submodules("services", filter=lambda m: True)
    + collect_submodules("caatmaster_engine_host")
    + ["duckdb", "pyarrow", "sklearn", "statsmodels", "scipy", "sqlalchemy.dialects.sqlite",
       "matplotlib.backends.backend_agg", "cycler", "xlsxwriter", "fastexcel", "openpyxl", "keyring.backends.Windows"]
)

a = Analysis(
    ["run_engine.py"],
    pathex=[SPECPATH, ENGINE_SRC, os.path.dirname(ENGINE_SRC)],
    hiddenimports=hidden,
    datas=collect_data_files("polars") + collect_data_files("duckdb") + collect_data_files("matplotlib"),
    excludes=["PySide6", "shiboken6", "pyqtgraph", "qtawesome", "matplotlib.backends.backend_qtagg", "tkinter",
              "pkg_resources", "setuptools", "torch", "tensorflow", "transformers", "IPython", "jupyter", "notebook"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="caatmaster-engine",
          console=True, upx=False)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name="caatmaster-engine")
