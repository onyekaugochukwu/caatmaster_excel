"""Entry point: ``python -m caatmaster_engine_host [--workdir DIR]``."""
from __future__ import annotations

import argparse
import logging
import sys


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(prog="caatmaster-engine", description=__doc__)
    parser.add_argument("--workdir", help="Folder for Arrow exchange files (default: a new temp folder)")
    parser.add_argument("--log-level", default="INFO")
    args = parser.parse_args(argv)

    logging.basicConfig(stream=sys.stderr, level=args.log_level.upper(),
                        format="%(asctime)s %(levelname)s %(name)s: %(message)s")

    from .engine_paths import add_engine_to_path
    add_engine_to_path()

    # Headless: never touch the desktop app's QSettings store.
    from core import app_settings
    app_settings.use_json_backend()

    import os
    os.environ.setdefault("MPLBACKEND", "Agg")   # charts are rendered to PNG files

    from .server import run
    run(args.workdir)
    return 0


if __name__ == "__main__":
    sys.exit(main())
