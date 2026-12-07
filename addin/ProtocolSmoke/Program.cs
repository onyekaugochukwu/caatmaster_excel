// Smoke test for the add-in's non-Excel code: EngineClient (JSON-RPC over stdio),
// the json_columns exchange format and BenfordMath, run against the real engine.
// Build:  mcs (or csc) Program.cs ../CaatMaster.ExcelAddIn/{EngineClient,Json,TableIO,Log,Functions}.cs + Excel-DNA (or the stub)
// Run:    CAATMASTER_ENGINE_CMD="python -m caatmaster_engine_host" CAATMASTER_ENGINE_CWD=<repo>/engine ProtocolSmoke.exe
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using CaatMaster.ExcelAddIn;

public static class Program
{
    static int failures;
    static void Check(bool ok, string what) { Console.WriteLine((ok ? "PASS " : "FAIL ") + what); Console.Out.Flush(); if (!ok) failures++; }
    static Dictionary<string, object> D(params object[] kv)
    {
        var d = new Dictionary<string, object>();
        for (int i = 0; i + 1 < kv.Length; i += 2) d[(string)kv[i]] = kv[i + 1];
        return d;
    }
    static void Step(string what) { Console.WriteLine("... " + what); Console.Out.Flush(); }

    public static int Main()
    {
        try { return Run(); }
        catch (Exception ex)
        {
            Console.WriteLine("ERROR " + ex);
            Console.Out.Flush();
            return 2;
        }
    }

    static int Run()
    {
        var rng = new Random(7);
        var amounts = Enumerable.Range(0, 3000).Select(_ => Math.Round(Math.Pow(10, 1 + 6 * rng.NextDouble()), 2)).ToArray();
        using (var engine = new EngineClient { StartupTimeout = TimeSpan.FromSeconds(120), CallTimeout = TimeSpan.FromMinutes(3) })
        {
            Step("starting engine: " + Environment.GetEnvironmentVariable("CAATMASTER_ENGINE_CMD"));
            engine.EnsureStarted();
            Check(engine.ReadyInfo != null && Json.Int(engine.ReadyInfo, "protocol") == 2, "engine ready, protocol 2");

            Step("list_operations");
            var ops = Json.Arr(engine.CallAsync("list_operations").Result);
            Check(ops.Length > 100, $"list_operations returned {ops.Length} operations");

            var t = new ColumnTable();
            t.Columns.AddRange(new[] { "JE_ID", "Description", "Amount", "Posted" });
            t.Types.AddRange(new[] { "string", "string", "number", "date" });
            t.Data.Add(amounts.Select((_, i) => (object)("JE-" + i)).ToArray());
            t.Data.Add(amounts.Select((_, i) => (object)(i % 2 == 0 ? "Office rent – VI" : "Payroll")).ToArray());
            t.Data.Add(amounts.Select(a => (object)a).ToArray());
            t.Data.Add(amounts.Select((_, i) => (object)(46023.0 + i % 365)).ToArray());
            var path = Path.Combine(Path.GetTempPath(), "caat_smoke.json");
            t.Save(path);

            Step("load_table");
            var loaded = engine.CallObjectAsync("load_table", new Dictionary<string, object> { ["name"] = "Journal", ["path"] = path, ["format"] = "json_columns" }).Result;
            var id = Json.Str(loaded, "dataset_id");
            Check(Json.Int(loaded, "rows") == amounts.Length, "load_table rows match");

            var summary = engine.CallObjectAsync("benford", new Dictionary<string, object> { ["dataset_id"] = id, ["column"] = "Amount" }).Result;
            var local = BenfordMath.Compute(amounts, 1, 10);
            Check(Math.Abs(Json.Num(Json.Get(summary, "mad")) - local.Mad) < 1e-4, $"C# MAD {local.Mad} matches engine {Json.Get(summary, "mad")}");
            Check(Json.Str(summary, "conformity") == local.Conformity, "conformity verdict matches");

            var run = engine.CallObjectAsync("run_operation", new Dictionary<string, object>
            {
                ["dataset_id"] = id, ["operation_id"] = "split_columns_by_delimiter",
                ["params"] = new Dictionary<string, object> { ["column"] = "Description", ["delimiter"] = "custom", ["custom_delimiter"] = " – " },
            }).Result;
            Check(Json.Arr(Json.Get(run, "created_columns")).Length > 0, "run_operation created columns");

            var export = engine.CallObjectAsync("export", new Dictionary<string, object> { ["dataset_id"] = id, ["format"] = "json_columns" }).Result;
            var back = ColumnTable.Load(Json.Str(export, "path"));
            Check(back.RowCount == amounts.Length && back.Columns.Count > 4, $"export round trip: {back.RowCount} rows, {back.Columns.Count} columns");
            Check(back.Types[back.Columns.IndexOf("Posted")] == "date" && Json.Num(back.Data[back.Columns.IndexOf("Posted")][1]) == 46024.0, "dates survive as Excel serials");

            try { engine.CallAsync("describe", new Dictionary<string, object> { ["dataset_id"] = "nope" }).Wait(); Check(false, "bad id raises"); }
            catch (AggregateException ex) { Check(ex.InnerException is EngineException, "bad id raises EngineException: " + ex.InnerException.Message); }

            var sql = engine.CallObjectAsync("sql", new Dictionary<string, object> { ["query"] = "SELECT COUNT(*) AS n FROM journal WHERE Amount >= 1000" }).Result;
            Check(Json.Int(sql, "rows") == 1, "sql over loaded dataset");

            // ---- protocol 2: forms, previews, steps, reports, findings, charts, projects
            Step("operation_form / preview_operation");
            var form = engine.CallObjectAsync("operation_form", D("dataset_id", id, "operation_id", "audit_benford_law")).Result;
            Check(Json.Objects(Json.Get(form, "fields")).Any(f => Json.Str(f, "kind") == "column"), "operation_form returns typed fields");
            var preview = engine.CallObjectAsync("preview_operation", D("dataset_id", id, "operation_id", "audit_benford_law", "values", D("column", "Amount"))).Result;
            Check(Json.Str(preview, "error") == "" && Json.Obj(Json.Get(preview, "report")) != null, "preview returns rows and a report");
            var conds = new List<object> { D("column", "Amount", "operator", ">=", "value", 1000.0) };
            var fp = engine.CallObjectAsync("preview_operation", D("dataset_id", id, "operation_id", "filter_advanced", "values", D("conditions", conds))).Result;
            Check(Json.Str(fp, "error") == "" && Json.Int(fp, "rows_after") < amounts.Length, "condition builder values preview: " + Json.Int(fp, "rows_after") + " rows");

            Step("run with form values, steps, report");
            var applied = engine.CallObjectAsync("run_operation", D("dataset_id", id, "operation_id", "audit_benford_law", "values", D("column", "Amount"))).Result;
            int n = Json.Int(applied, "steps");
            var steps = Json.Objects(engine.CallAsync("steps", D("dataset_id", id)).Result).ToList();
            Check(steps.Count == n && Json.Bool(steps.Last(), "has_report"), "steps list includes the report flag");
            var rep = engine.CallObjectAsync("step_report", D("dataset_id", id, "step", n)).Result;
            Check(Json.Str(rep, "verdict").Length > 0, "step_report verdict: " + Json.Str(rep, "verdict"));
            engine.CallObjectAsync("set_step_enabled", D("dataset_id", id, "step", n, "enabled", false)).Wait();
            Check(!Json.Bool(Json.Objects(engine.CallAsync("steps", D("dataset_id", id)).Result).Last(), "enabled"), "step switched off");
            engine.CallObjectAsync("set_step_enabled", D("dataset_id", id, "step", n, "enabled", true)).Wait();

            var newDs = engine.CallObjectAsync("run_operation", D("dataset_id", id, "operation_id", "group_summary",
                "values", D("group_columns", new List<object> { "Description" }, "value_column", "Amount"), "as_new_dataset", true, "new_name", "By_description")).Result;
            Check(Json.Bool(newDs, "created_dataset") && Json.Int(newDs, "rows") == 2, "operation as a new dataset");

            var outl = engine.CallObjectAsync("run_operation", D("dataset_id", id, "operation_id", "audit_outlier_detection", "params", D("column", "Amount"))).Result;
            var findings = Json.Objects(engine.CallAsync("findings").Result).ToList();
            Check(findings.Any(f => Json.Str(f, "column") == "is_outlier"), "findings list the outlier flag");

            Step("chart, report, project save/open");
            var chart = engine.CallObjectAsync("chart", D("dataset_id", id, "chart_type", "histogram", "params", D("column", "Amount"))).Result;
            Check(File.Exists(Json.Str(chart, "path")) && new FileInfo(Json.Str(chart, "path")).Length > 3000, "chart PNG rendered");
            var html = Path.Combine(Path.GetTempPath(), "caat_smoke_report.html");
            engine.CallObjectAsync("export_report", D("path", html, "title", "Smoke")).Wait();
            Check(File.ReadAllText(html).Contains("Audit trail"), "engagement report written");
            var caat = Path.Combine(Path.GetTempPath(), "caat_smoke.caat");
            engine.CallObjectAsync("save_project", D("path", caat)).Wait();
            engine.CallObjectAsync("new_project", D("name", "Empty")).Wait();
            var opened = engine.CallObjectAsync("open_project", D("path", caat)).Result;
            Check(Json.Arr(Json.Get(opened, "datasets")).Length == 3, "project saved and reopened with its datasets");
        }
        Console.WriteLine(failures == 0 ? "ALL PASSED" : failures + " FAILED");
        return failures == 0 ? 0 : 1;
    }
}
