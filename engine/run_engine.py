"""PyInstaller entry point for caatmaster-engine.exe."""
import sys

from caatmaster_engine_host.__main__ import main

if __name__ == "__main__":
    sys.exit(main())
