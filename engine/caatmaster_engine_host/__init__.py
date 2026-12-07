"""Headless CaatMaster engine host for the Excel add-in.

The add-in starts this as a child process and talks to it with JSON-RPC 2.0,
one JSON object per line over stdin/stdout. Tables travel as exchange files
in a temp folder rather than inside JSON, so large ranges stay fast. The
session is a CaatMaster Project, saved as the same .caat file the desktop
apps open.

The engine itself (``core`` and ``services``) is the same code the desktop
app runs, taken from the ``caatmaster_pyside`` repo (vendored as a git
submodule). ``engine_paths.add_engine_to_path()`` makes it importable.
"""

__version__ = "0.2.0"
PROTOCOL_VERSION = 2
