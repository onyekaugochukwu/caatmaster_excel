"""The add-in's workflows end to end over stdio: projects, file import,
operation forms and previews, steps, two-dataset operations, reports,
findings, SQL, charts, the engagement report and the AI assistant."""
import json
import random
import sys
from pathlib import Path

import polars as pl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_engine_host import Engine  # noqa: E402


@pytest.fixture(scope="module")
def eng(tmp_path_factory):
    e = Engine(tmp_path_factory.mktemp("wf"))
    yield e
    e.close()


def ok(resp):
    assert "error" not in resp, resp.get("error")
    return resp["result"]


@pytest.fixture(scope="module")
def files(tmp_path_factory):
    d = tmp_path_factory.mktemp("files")
    rng = random.Random(3)
    accounts = ["4000 Revenue", "6100 Travel", "6400 Consulting", "6500 Rent"]
    gl = pl.DataFrame({
        "JE_ID": [f"JE-{i}" for i in range(600)],
        "Account": [rng.choice(accounts) for _ in range(600)],
        "Vendor_ID": [f"V{rng.randint(1, 12)}" for _ in range(600)],
        "Description": [rng.choice(["Hotel – Abuja", "Advisory – Q1", "Rent – VI"]) for _ in range(600)],
        "Amount": [round(10 ** rng.uniform(2, 6.5), 2) for _ in range(600)],
    })
    vendors = pl.DataFrame({"Vendor_ID": [f"V{i}" for i in range(1, 13)], "Vendor_Name": [f"Vendor {i}" for i in range(1, 13)]})
    gl.write_csv(d / "gl.csv")
    vendors.write_excel(d / "vendors.xlsx", worksheet="Master")
    return d


def test_project_import_and_forms(eng, files):
    info = ok(eng.call("new_project", name="FY26 audit", client="Acme"))
    assert info["name"] == "FY26 audit" and info["datasets"] == []
    gl = ok(eng.call("import_file", path=str(files / "gl.csv")))
    assert gl["rows"] == 600 and gl["name"] == "gl"
    assert ok(eng.call("excel_sheets", path=str(files / "vendors.xlsx"))) == ["Master"]
    v = ok(eng.call("import_file", path=str(files / "vendors.xlsx"), sheet="Master", name="Vendors"))
    assert v["rows"] == 12
    form = ok(eng.call("operation_form", dataset_id=gl["dataset_id"], operation_id="join_datasets"))
    kinds = {f["key"]: f["kind"] for f in form["fields"]}
    assert kinds["right_dataset"] == "dataset" and kinds["right_key"] == "rightColumn"
    assert form["other_datasets"] == ["Vendors"] and "Vendor_ID" in form["dataset_columns"]["Vendors"]
    wiz = ok(eng.call("operation_form", dataset_id=gl["dataset_id"], operation_id="ifrs16_lease_liability"))
    assert any(f["kind"] == "roles" for f in wiz["fields"])
    eng.gl, eng.vendors = gl["dataset_id"], v["dataset_id"]


def test_preview_and_run(eng):
    p = ok(eng.call("preview_operation", dataset_id=eng.gl, operation_id="audit_benford_law", values={"column": "Amount"}))
    assert p["error"] == "" and p["report"]["chart"]["labels"][0] == "1" and p["new_columns"]
    bad = ok(eng.call("preview_operation", dataset_id=eng.gl, operation_id="audit_benford_law", values={}))
    assert "required" in bad["error"]
    r = ok(eng.call("run_operation", dataset_id=eng.gl, operation_id="audit_benford_law", values={"column": "Amount"}))
    assert r["steps"] == 1 and r["created_columns"]
    r = ok(eng.call("run_operation", dataset_id=eng.gl, operation_id="audit_outlier_detection", params={"column": "Amount"}))
    assert r["steps"] == 2
    steps = ok(eng.call("steps", dataset_id=eng.gl))
    assert steps[0]["has_report"] and steps[0]["description"]
    rep = ok(eng.call("step_report", dataset_id=eng.gl, step=1))
    assert rep["verdict"] and rep["tables"]
    f = ok(eng.call("findings"))
    assert any(x["column"] == "is_outlier" for x in f)
    flagged = ok(eng.call("export", dataset_id=eng.gl, format="json_columns", filter_column="is_outlier"))
    assert flagged["rows"] == next(x["count"] for x in f if x["column"] == "is_outlier")


def test_step_management(eng):
    ok(eng.call("set_step_enabled", dataset_id=eng.gl, step=2, enabled=False))
    assert ok(eng.call("steps", dataset_id=eng.gl))[1]["enabled"] is False
    ok(eng.call("set_step_enabled", dataset_id=eng.gl, step=2, enabled=True))
    ok(eng.call("move_step", dataset_id=eng.gl, step=2, delta=-1))
    assert ok(eng.call("steps", dataset_id=eng.gl))[0]["operation_id"] == "audit_outlier_detection"
    d = ok(eng.call("delete_step", dataset_id=eng.gl, step=1))
    assert d["steps"] == 1


def test_new_dataset_and_join(eng):
    s = ok(eng.call("run_operation", dataset_id=eng.gl, operation_id="group_summary",
                    values={"group_columns": ["Account"], "value_column": "Amount"}, as_new_dataset=True, new_name="By_account"))
    assert s["created_dataset"] and s["name"] == "By_account" and s["rows"] == 4
    j = ok(eng.call("run_operation", dataset_id=eng.gl, operation_id="join_datasets",
                    values={"right_dataset": "Vendors", "left_key": "Vendor_ID", "right_key": "Vendor_ID", "join_type": "left"}))
    assert j["rows"] == 600 and any(c["name"] == "Vendor_Name" for c in j["columns"]) and len(j["parents"]) == 2


def test_sql_chart_report_and_save(eng, tmp_path):
    ok(eng.call("set_parameters", parameters={"threshold": 100000}))
    q = ok(eng.call("sql", query="SELECT Account, COUNT(*) n FROM gl WHERE Amount > {{threshold}} GROUP BY 1",
                    create_dataset=False))
    assert q["rows"] >= 1 and q["columns"][0]["name"] == "Account"
    assert any(t["table"] == "gl" for t in ok(eng.call("sql_schema")))
    c = ok(eng.call("chart", dataset_id=eng.gl, chart_type="bar", params={"category_column": "Account", "value_column": "Amount"},
                    title="Totals", pin=True))
    assert Path(c["path"]).stat().st_size > 5000
    for ext in ("html", "xlsx"):
        out = ok(eng.call("export_report", path=str(tmp_path / f"report.{ext}"), title="FY26", author="Test"))
        assert Path(out["path"]).stat().st_size > 2000
    assert "Benford" in (tmp_path / "report.html").read_text(encoding="utf-8")
    saved = ok(eng.call("save_project", path=str(tmp_path / "fy26.caat")))
    assert saved["dirty"] is False
    ok(eng.call("new_project"))
    opened = ok(eng.call("open_project", path=str(tmp_path / "fy26.caat")))
    names = [d["name"] for d in opened["datasets"]]
    assert {"gl", "Vendors", "By_account"} <= set(names)
    gl = next(d for d in opened["datasets"] if d["name"] == "gl")
    assert gl["steps"] == 1   # the Benford step survives save and reopen (the join made a dataset)
    eng.gl = gl["dataset_id"]


def test_reload_from_excel_replays_steps(eng, tmp_path):
    df = pl.DataFrame({"JE_ID": ["X1", "X2"], "Account": ["6100 Travel"] * 2, "Vendor_ID": ["V1", "V2"],
                       "Description": ["a", "b"], "Amount": [10.0, 99999999.0]})
    path = tmp_path / "x.json"
    from caatmaster_engine_host import exchange
    exchange.write_json_columns(df, path)
    r = ok(eng.call("load_table", name="gl", path=str(path), format="json_columns", replace=True))
    assert r["rows"] == 2 and r["replayed_steps"] == 1


def test_ai_assistant_offline(eng):
    assert ok(eng.call("ai_install_demo"))["configured"]
    ds = next(d for d in ok(eng.call("list_datasets")) if d["name"] == "By_account")
    ans = ok(eng.call("ai_chat", message="Filter to journals just under the 5m limit", dataset_id=eng.gl))
    assert ans["kind"] in ("operation", "answer")
    ok(eng.call("ai_clear"))
    assert ds["rows"] == 4
