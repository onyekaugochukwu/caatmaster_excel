"""End-to-end tests: start the engine host as the add-in would and talk to it
over stdio. Also unit tests for the Benford summary."""
import json
import math
import random
import subprocess
import sys
from pathlib import Path

import polars as pl
import pytest

ENGINE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ENGINE_DIR))

from caatmaster_engine_host import benford  # noqa: E402
from caatmaster_engine_host.session import substitute_parameters, RpcError  # noqa: E402


class Engine:
    """Minimal stand-in for the C# EngineClient."""

    def __init__(self, workdir: Path):
        self.proc = subprocess.Popen(
            [sys.executable, "-m", "caatmaster_engine_host", "--workdir", str(workdir), "--log-level", "WARNING"],
            cwd=ENGINE_DIR, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", bufsize=1,
        )
        self.ready = json.loads(self.proc.stdout.readline())
        self._id = 0

    def call(self, method, **params):
        self._id += 1
        self.proc.stdin.write(json.dumps({"jsonrpc": "2.0", "id": self._id, "method": method, "params": params}) + "\n")
        self.proc.stdin.flush()
        resp = json.loads(self.proc.stdout.readline())
        assert resp["id"] == self._id
        return resp

    def close(self):
        try:
            self.call("shutdown")
        finally:
            self.proc.wait(timeout=30)


@pytest.fixture(scope="module")
def engine(tmp_path_factory):
    e = Engine(tmp_path_factory.mktemp("engine"))
    yield e
    e.close()


def benford_sample(n=5000, seed=7):
    rng = random.Random(seed)
    # Log-uniform over several orders of magnitude follows Benford closely.
    return [round(10 ** rng.uniform(1, 7), 2) for _ in range(n)]


def test_ready_and_ping(engine):
    assert engine.ready["method"] == "ready"
    r = engine.call("ping")["result"]
    assert r["protocol"] == 1


def test_list_operations_comes_from_registry(engine):
    ops = engine.call("list_operations")["result"]
    ids = {o["id"] for o in ops}
    assert {"audit_benford_law", "transpose", "combine_debit_credit", "split_columns_by_delimiter"} <= ids
    assert all(isinstance(o["category"], str) for o in ops)


def test_load_arrow_run_operation_export(engine, tmp_path):
    src = tmp_path / "gl.arrow"
    pl.DataFrame({
        "JE_ID": ["JE-1", "JE-2", "JE-3"],
        "Description": ["Office rent – VI", "Payroll", "Billboard – Lekki"],
        "Amount": [66655.09, 12494.91, 130289.49],
    }).write_ipc(src)
    loaded = engine.call("load_table", name="Journal", path=str(src))["result"]
    assert loaded["rows"] == 3
    ds = loaded["dataset_id"]

    r = engine.call("run_operation", dataset_id=ds, operation_id="split_columns_by_delimiter",
                    params={"column": "Description", "delimiter": "custom", "custom_delimiter": " – "})
    assert "error" not in r, r
    assert r["result"]["created_columns"]

    steps = engine.call("steps", dataset_id=ds)["result"]
    assert steps[0]["operation_id"] == "split_columns_by_delimiter"

    out = engine.call("export", dataset_id=ds)["result"]
    df = pl.read_ipc(out["path"])
    assert df.height == 3 and len(df.columns) > 3

    undone = engine.call("undo", dataset_id=ds)["result"]
    assert undone["steps"] == 0 and len(undone["columns"]) == 3


def test_inline_load_and_benford(engine):
    vals = benford_sample()
    r = engine.call("load_table", name="Amounts", columns=["Amount"], rows=[[v] for v in vals])["result"]
    summary = engine.call("benford", dataset_id=r["dataset_id"], column="Amount")["result"]
    assert summary["n"] == len(vals)
    assert len(summary["rows"]) == 9
    assert summary["conformity"] in ("Close conformity", "Acceptable conformity")
    assert math.isclose(sum(row["actual_pct"] for row in summary["rows"]), 100, abs_tol=0.05)


def test_sql_with_parameters(engine):
    engine.call("set_parameters", parameters={"sod_threshold": 1000})
    engine.call("load_table", name="GL Journal", columns=["je_id", "amount", "posted_by", "approved_by"],
                rows=[["JE-1", 5000, "a", "a"], ["JE-2", 500, "b", "b"], ["JE-3", 9000, "c", "d"]])
    r = engine.call("sql", query="SELECT je_id FROM gl_journal WHERE posted_by = approved_by "
                                 "AND amount >= {{sod_threshold}}")
    assert "error" not in r, r
    assert r["result"]["preview"] == [{"je_id": "JE-1"}]


def test_errors_are_reported_not_fatal(engine):
    r = engine.call("describe", dataset_id="nope")
    assert r["error"]["code"] == -32001
    r = engine.call("no_such_method")
    assert r["error"]["code"] == -32601
    assert engine.call("ping")["result"]["protocol"] == 1  # still alive


def test_benford_summary_flags_spike():
    vals = benford_sample(20000, seed=3) + [4_950_000.0] * 1500
    s = benford.summarize(pl.DataFrame({"Amount": vals}), "Amount")
    flagged = {r.digit for r in s.rows if r.flag}
    biggest_excess = max(s.rows, key=lambda r: r.diff_pp)
    assert biggest_excess.digit == "4" and "4" in flagged
    assert s.conformity != "Close conformity"


def test_benford_excludes_small_and_zero():
    s = benford.summarize(pl.DataFrame({"a": [0.0, 5.0, None, 12.0, -150.0]}), "a")
    assert s.n == 2 and s.excluded == 3


def test_parameter_substitution():
    q = substitute_parameters("x >= {{t}} AND n = {{ name }}", {"t": 10, "name": "O'Neil"})
    assert q == "x >= 10 AND n = 'O''Neil'"
    with pytest.raises(RpcError):
        substitute_parameters("{{missing}}", {})


def test_json_columns_round_trip(engine, tmp_path):
    src = tmp_path / "in.json"
    src.write_text(json.dumps({
        "columns": ["JE_ID", "Amount", "Posted", "Approved"],
        "types": ["string", "number", "date", "bool"],
        "data": [["JE-1", "JE-2"], [1250.5, None], [46023.0, 46024.5], [True, False]],
    }))
    r = engine.call("load_table", name="J", path=str(src), format="json_columns")["result"]
    dtypes = {c["name"]: c["dtype"] for c in r["columns"]}
    assert dtypes["Amount"] == "Float64" and dtypes["Posted"].startswith("Datetime") and dtypes["Approved"] == "Boolean"
    out = engine.call("export", dataset_id=r["dataset_id"], format="json_columns")["result"]
    doc = json.loads(Path(out["path"]).read_text())
    assert doc["types"] == ["string", "number", "date", "bool"]
    assert doc["data"][1] == [1250.5, None]
    assert doc["data"][2] == [46023.0, 46024.5]


def test_request_with_byte_order_mark(tmp_path):
    """The C# client on Windows may prefix the first request with a BOM."""
    e = Engine(tmp_path)
    try:
        e._id += 1
        e.proc.stdin.write("\ufeff" + json.dumps({"jsonrpc": "2.0", "id": e._id, "method": "ping"}) + "\n")
        e.proc.stdin.flush()
        resp = json.loads(e.proc.stdout.readline())
        assert resp.get("id") == e._id and "result" in resp, resp
    finally:
        e.close()
