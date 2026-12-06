"""JSON-RPC 2.0 over stdio, one JSON object per line.

stdout carries protocol messages only. Everything else the engine prints
(warnings, progress, library chatter) is redirected to stderr, which the
add-in writes to its log file.
"""
from __future__ import annotations

import datetime as _dt
import decimal
import io
import json
import logging
import os
import platform
import sys
import traceback
from typing import Any, Callable, Dict, Optional, TextIO

from . import PROTOCOL_VERSION, __version__
from .session import RpcError, Session

log = logging.getLogger("caatmaster.engine_host")

PARSE_ERROR, INVALID_REQUEST, METHOD_NOT_FOUND, INVALID_PARAMS, INTERNAL_ERROR = (
    -32700, -32600, -32601, -32602, -32603)


def _default(o: Any) -> Any:
    if isinstance(o, (_dt.date, _dt.datetime, _dt.time)):
        return o.isoformat()
    if isinstance(o, _dt.timedelta):
        return o.total_seconds()
    if isinstance(o, decimal.Decimal):
        return float(o)
    if isinstance(o, (set, tuple)):
        return list(o)
    return str(o)


def dumps(obj: Any) -> str:
    """JSON with NaN/inf turned into null (JSON has no NaN)."""
    return json.dumps(_clean_nan(obj), default=_default, separators=(",", ":"), allow_nan=False)


def _clean_nan(obj: Any) -> Any:
    if isinstance(obj, float) and (obj != obj or obj in (float("inf"), float("-inf"))):
        return None
    if isinstance(obj, dict):
        return {k: _clean_nan(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_clean_nan(v) for v in obj]
    return obj


class Server:
    def __init__(self, session: Session, out: TextIO):
        self.session = session
        self.out = out
        self.running = True
        self.methods: Dict[str, Callable[..., Any]] = {
            "ping": self.ping,
            "shutdown": self.shutdown,
            "list_operations": session.list_operations,
            "set_parameters": session.set_parameters,
            "load_table": session.load_table,
            "describe": session.describe,
            "list_datasets": session.list_datasets,
            "drop": session.drop,
            "run_operation": session.run_operation,
            "steps": session.steps,
            "undo": session.undo,
            "export": session.export,
            "benford": session.benford,
            "sql": session.sql,
        }

    def ping(self) -> Dict[str, Any]:
        return {
            "engine_host": __version__, "protocol": PROTOCOL_VERSION,
            "python": platform.python_version(), "pid": os.getpid(),
            "workdir": str(self.session.workdir),
        }

    def shutdown(self) -> Dict[str, Any]:
        self.running = False
        return {"ok": True}

    def handle(self, line: str) -> Optional[Dict[str, Any]]:
        try:
            req = json.loads(line)
        except json.JSONDecodeError as e:
            return {"jsonrpc": "2.0", "id": None, "error": {"code": PARSE_ERROR, "message": f"Parse error: {e}"}}
        if not isinstance(req, dict) or "method" not in req:
            return {"jsonrpc": "2.0", "id": req.get("id") if isinstance(req, dict) else None,
                    "error": {"code": INVALID_REQUEST, "message": "Invalid request"}}
        rid = req.get("id")
        method = self.methods.get(req["method"])
        if method is None:
            return {"jsonrpc": "2.0", "id": rid, "error": {"code": METHOD_NOT_FOUND, "message": f"Unknown method '{req['method']}'"}}
        params = req.get("params") or {}
        try:
            result = method(**params) if isinstance(params, dict) else method(*params)
        except TypeError as e:
            return {"jsonrpc": "2.0", "id": rid, "error": {"code": INVALID_PARAMS, "message": str(e)}}
        except RpcError as e:
            return {"jsonrpc": "2.0", "id": rid, "error": {"code": e.code, "message": str(e), "data": e.data}}
        except Exception as e:
            log.error("Unhandled error in %s:\n%s", req["method"], traceback.format_exc())
            return {"jsonrpc": "2.0", "id": rid, "error": {"code": INTERNAL_ERROR, "message": f"{type(e).__name__}: {e}"}}
        if rid is None:  # notification
            return None
        return {"jsonrpc": "2.0", "id": rid, "result": result}

    def serve(self, inp: TextIO) -> None:
        self._send({"jsonrpc": "2.0", "method": "ready", "params": self.ping()})
        for line in inp:
            # .NET Framework's Process.StandardInput writer can emit a UTF-8
            # byte-order mark before the first request on Windows; without
            # stripping it the first request fails to parse.
            line = line.lstrip("\ufeff").strip()
            if not line:
                continue
            resp = self.handle(line)
            if resp is not None:
                self._send(resp)
            if not self.running:
                break

    def _send(self, msg: Dict[str, Any]) -> None:
        self.out.write(dumps(msg) + "\n")
        self.out.flush()


def run(workdir: Optional[str] = None) -> None:
    # Keep the real stdout for protocol messages only.
    proto_out = io.TextIOWrapper(os.fdopen(os.dup(sys.stdout.fileno()), "wb"), encoding="utf-8", newline="\n")
    sys.stdout = sys.stderr
    inp = io.TextIOWrapper(sys.stdin.buffer, encoding="utf-8-sig")
    Server(Session(workdir), proto_out).serve(inp)
