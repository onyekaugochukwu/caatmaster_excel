"""Locate the CaatMaster engine source and put it on sys.path.

Search order:
1. CAATMASTER_ENGINE_SRC environment variable (a ``src`` folder).
2. A frozen build (PyInstaller): ``<bundle>/engine_src``.
3. The git submodule: ``<repo>/vendor/caatmaster_pyside/src``.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path


class EngineNotFound(RuntimeError):
    pass


def find_engine_src() -> Path:
    candidates = []
    env = os.environ.get("CAATMASTER_ENGINE_SRC")
    if env:
        candidates.append(Path(env))
    bundle = getattr(sys, "_MEIPASS", None)
    if bundle:
        candidates.append(Path(bundle) / "engine_src")
    repo_root = Path(__file__).resolve().parents[2]
    candidates.append(repo_root / "vendor" / "caatmaster_pyside" / "src")

    for path in candidates:
        if (path / "core" / "operation_registry.py").is_file():
            return path
    tried = ", ".join(str(p) for p in candidates)
    raise EngineNotFound(
        "CaatMaster engine source not found. Run `git submodule update --init` "
        f"or set CAATMASTER_ENGINE_SRC. Tried: {tried}"
    )


def add_engine_to_path() -> Path:
    if getattr(sys, "frozen", False):
        # PyInstaller builds compile core/ and services/ into the bundle.
        try:
            import core.operation_registry  # noqa: F401
            return Path(getattr(sys, "_MEIPASS", "."))
        except ImportError:
            pass
    src = find_engine_src()
    # The engine imports both `core.x` and `src.core.x`, so both the src
    # folder and its parent must be importable.
    for p in (str(src), str(src.parent)):
        if p not in sys.path:
            sys.path.insert(0, p)
    return src
