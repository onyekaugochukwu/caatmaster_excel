using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// Ribbon commands. Excel objects are touched only on Excel's main thread:
    /// each command reads what it needs from Excel, sends the work to the engine
    /// in the background, then writes results back via ExcelAsyncUtil.QueueAsMacro.
    /// </summary>
    internal static class Commands
    {
        private static dynamic App => ExcelDnaUtil.Application;
        private static string _lastSql;

        private static string ExchangeFolder
        {
            get
            {
                var dir = Path.Combine(Path.GetTempPath(), "CaatMaster");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        // ------------------------------------------------------------------ helpers
        private static void Status(string text)
        {
            try { App.StatusBar = text ?? (object)false; } catch { /* Excel busy */ }
        }

        private static void ShowError(Exception ex)
        {
            var inner = ex is AggregateException ae && ae.InnerException != null ? ae.InnerException : ex;
            Log.Error("Command failed", inner);
            MessageBox.Show(inner.Message, "CaatMaster", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <summary>Run engine work off the UI thread, then continue on Excel's main thread.</summary>
        private static void Background<T>(string status, Func<Task<T>> work, Action<T> onMainThread)
        {
            Status(status);
            Task.Run(async () =>
            {
                try
                {
                    var result = await work().ConfigureAwait(false);
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { onMainThread(result); }
                        catch (Exception ex) { ShowError(ex); }
                        finally { Status(null); }
                    });
                }
                catch (Exception ex)
                {
                    ExcelAsyncUtil.QueueAsMacro(() => { Status(null); ShowError(ex); });
                }
            });
        }

        private static Dictionary<string, object> RequireDataset()
        {
            var active = AddIn.State.Active;
            if (active != null) return active;
            MessageBox.Show("Select a table in Excel and click Load Selection first.", "CaatMaster",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return null;
        }

        private static Dictionary<string, object> P(params object[] kv)
        {
            var d = new Dictionary<string, object>();
            for (int i = 0; i + 1 < kv.Length; i += 2) d[(string)kv[i]] = kv[i + 1];
            return d;
        }

        /// <summary>Export a dataset from the engine and write it to a new sheet.</summary>
        private static async Task<ColumnTable> FetchTable(string datasetId)
        {
            var export = await AddIn.Engine.CallObjectAsync("export",
                P("dataset_id", datasetId, "format", "json_columns", "max_rows", TableIO.MaxSheetRows - 1)).ConfigureAwait(false);
            var path = Json.Str(export, "path");
            try { return ColumnTable.Load(path); }
            finally { try { File.Delete(path); } catch { } }
        }

        private static void WriteResult(ColumnTable table, string sheetName, string tableName, int totalRows)
        {
            bool truncated;
            TableIO.WriteToNewSheet((object)App, table, sheetName, tableName, out truncated);
            if (truncated || totalRows > table.RowCount)
                MessageBox.Show($"The result has {totalRows:N0} rows. Excel shows the first {table.RowCount:N0}; the full result stays in the engine.",
                    "CaatMaster", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // ------------------------------------------------------------------ commands
        public static void LoadSelection()
        {
            try
            {
                dynamic app = App;
                string name;
                dynamic range = TableIO.ResolveSourceRange((object)app, out name);
                bool header = TableIO.LooksLikeHeader((object)range);
                if (!header)
                {
                    var answer = MessageBox.Show("Does the first row contain column names?", "CaatMaster",
                        MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (answer == DialogResult.Cancel) return;
                    header = answer == DialogResult.Yes;
                }

                ColumnTable table = TableIO.ReadRange((object)range, header);
                if (table.RowCount == 0) { MessageBox.Show("The selected range has no data rows.", "CaatMaster"); return; }

                var path = Path.Combine(ExchangeFolder, Guid.NewGuid().ToString("N") + ".json");
                table.Save(path);
                var source = P("kind", "excel", "workbook", (string)app.ActiveWorkbook.Name,
                               "sheet", (string)range.Worksheet.Name, "address", (string)range.Address[false, false]);

                Background($"CaatMaster: loading {table.RowCount:N0} rows…",
                    () => AddIn.Engine.CallObjectAsync("load_table", P("name", name, "path", path, "format", "json_columns", "source", source)),
                    described =>
                    {
                        try { File.Delete(path); } catch { }
                        AddIn.State.Remember(described);
                        Ribbon.Invalidate();
                        MessageBox.Show($"Loaded '{name}' into CaatMaster: {Json.Int(described, "rows"):N0} rows × {AddIn.State.ColumnNames(described).Count()} columns.",
                            "CaatMaster", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    });
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public static void RunOperation(string operationId)
        {
            try
            {
                var ds = RequireDataset();
                if (ds == null) return;
                var op = AddIn.Operations?.FirstOrDefault(o => Json.Str(o, "id") == operationId);
                if (op == null) { MessageBox.Show("This operation is not available yet. Is the engine running?", "CaatMaster"); return; }

                var dsName = Json.Str(ds, "name");
                Dictionary<string, object> parameters;
                using (var form = new OperationForm(op, AddIn.State.ColumnNames(ds).ToList(), dsName))
                {
                    if (form.ShowDialog() != DialogResult.OK) return;
                    parameters = form.Parameters;
                }

                var id = Json.Str(ds, "dataset_id");
                var title = Json.Str(op, "display_name");
                Background($"CaatMaster: {title}…",
                    async () =>
                    {
                        var described = await AddIn.Engine.CallObjectAsync("run_operation",
                            P("dataset_id", id, "operation_id", operationId, "params", parameters)).ConfigureAwait(false);
                        var table = await FetchTable(id).ConfigureAwait(false);
                        return Tuple.Create(described, table);
                    },
                    r =>
                    {
                        AddIn.State.Remember(r.Item1);
                        Ribbon.Invalidate();
                        WriteResult(r.Item2, $"{dsName} - {title}", dsName + "_step" + Json.Int(r.Item1, "steps"), Json.Int(r.Item1, "rows"));
                    });
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public static void Benford()
        {
            try
            {
                var ds = RequireDataset();
                if (ds == null) return;
                var dsName = Json.Str(ds, "name");
                string column; int digits; double minValue; bool addRows;
                using (var form = new BenfordForm(AddIn.State.NumericColumns(ds), dsName))
                {
                    if (form.ShowDialog() != DialogResult.OK) return;
                    column = form.Column; digits = form.Digits; minValue = form.MinValue; addRows = form.AddRowColumns;
                }
                var id = Json.Str(ds, "dataset_id");

                Background("CaatMaster: Benford's Law…",
                    async () =>
                    {
                        var summary = await AddIn.Engine.CallObjectAsync("benford",
                            P("dataset_id", id, "column", column, "digits", digits, "min_value", minValue)).ConfigureAwait(false);
                        Dictionary<string, object> described = null;
                        if (addRows)
                            described = await AddIn.Engine.CallObjectAsync("run_operation",
                                P("dataset_id", id, "operation_id", "audit_benford_law", "params", P("column", column))).ConfigureAwait(false);
                        return Tuple.Create(summary, described);
                    },
                    r =>
                    {
                        if (r.Item2 != null) { AddIn.State.Remember(r.Item2); Ribbon.Invalidate(); }
                        BenfordSheet.Write((object)App, dsName, r.Item1);
                    });
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public static void Sql()
        {
            try
            {
                if (AddIn.State.Datasets.Count == 0) { RequireDataset(); return; }
                var tables = AddIn.State.Datasets.Values
                    .Select(d => Regex.Replace(Json.Str(d, "name"), @"\W+", "_").Trim('_').ToLowerInvariant())
                    .Distinct().ToList();
                string query;
                using (var form = new SqlForm(tables, _lastSql))
                {
                    if (form.ShowDialog() != DialogResult.OK) return;
                    query = form.Query;
                }
                _lastSql = query;

                Background("CaatMaster: running SQL…",
                    async () =>
                    {
                        var described = await AddIn.Engine.CallObjectAsync("sql", P("query", query, "name", "SQL result", "preview_rows", 0)).ConfigureAwait(false);
                        var table = await FetchTable(Json.Str(described, "dataset_id")).ConfigureAwait(false);
                        return Tuple.Create(described, table);
                    },
                    r =>
                    {
                        AddIn.State.Remember(r.Item1);
                        Ribbon.Invalidate();
                        WriteResult(r.Item2, "SQL result", "SQL_result", Json.Int(r.Item1, "rows"));
                    });
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public static void ShowSteps()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: reading steps…",
                () => AddIn.Engine.CallAsync("steps", P("dataset_id", id)),
                steps =>
                {
                    var lines = Json.Objects(steps).Select(s => $"{Json.Int(s, "step")}. {Json.Str(s, "display_name")}").ToList();
                    MessageBox.Show(lines.Count == 0 ? "No steps yet: this is the data as loaded." : string.Join(Environment.NewLine, lines),
                        "Applied steps · " + Json.Str(ds, "name"));
                });
        }

        public static void Undo()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: undoing last step…",
                () => AddIn.Engine.CallObjectAsync("undo", P("dataset_id", id)),
                described =>
                {
                    AddIn.State.Remember(described);
                    Ribbon.Invalidate();
                    MessageBox.Show($"Last step removed. {Json.Int(described, "steps")} step(s) remain. Run an operation to write the updated data.",
                        "CaatMaster");
                });
        }

        /// <summary>Replace =CAAT.… formulas with their values so the workbook can be
        /// opened without the add-in (otherwise those cells show #NAME?).</summary>
        public static void ConvertCaatFormulasToValues()
        {
            try
            {
                dynamic wb = App.ActiveWorkbook;
                int converted = 0;
                foreach (dynamic ws in wb.Worksheets)
                {
                    dynamic formulas;
                    try { formulas = ws.UsedRange.SpecialCells(-4123 /* xlCellTypeFormulas */); }
                    catch { continue; } // no formulas on this sheet
                    foreach (dynamic cell in formulas.Cells)
                    {
                        string f = cell.Formula as string;
                        if (f != null && f.IndexOf("CAAT.", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            cell.Value2 = cell.Value2;
                            converted++;
                        }
                    }
                }
                MessageBox.Show(converted == 0 ? "No CAAT formulas found in this workbook." : $"Converted {converted:N0} CAAT formula cell(s) to values.",
                    "CaatMaster");
            }
            catch (Exception ex) { ShowError(ex); }
        }
    }
}
