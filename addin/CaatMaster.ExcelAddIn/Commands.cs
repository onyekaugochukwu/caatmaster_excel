using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// Ribbon and task-pane commands. Excel objects are touched only on Excel's
    /// main thread: commands read what they need, send work to the engine in
    /// the background, then write results back via ExcelAsyncUtil.QueueAsMacro.
    /// Dialogs are modal on Excel's main thread and call the engine themselves.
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

        // ================================================================ helpers
        public static Dictionary<string, object> P(params object[] kv)
        {
            var d = new Dictionary<string, object>();
            for (int i = 0; i + 1 < kv.Length; i += 2) d[(string)kv[i]] = kv[i + 1];
            return d;
        }

        private static void Status(string text)
        {
            try { App.StatusBar = text ?? (object)false; } catch { /* Excel busy */ }
        }

        private static string Message(Exception ex)
        {
            var inner = ex is AggregateException ae && ae.InnerException != null ? ae.InnerException : ex;
            return inner.Message;
        }

        private static void ShowError(Exception ex)
        {
            Log.Error("Command failed", ex);
            MessageBox.Show(Message(ex), "CaatMaster", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private static void Info(string text) => MessageBox.Show(text, "CaatMaster", MessageBoxButtons.OK, MessageBoxIcon.Information);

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

        /// <summary>Fire-and-forget engine call (errors are logged).</summary>
        public static void Fire(string method, params object[] kv)
        {
            Task.Run(async () =>
            {
                try { await AddIn.Engine.CallAsync(method, P(kv)).ConfigureAwait(false); }
                catch (Exception ex) { Log.Error(method, ex); }
            });
        }

        /// <summary>Re-read datasets and project info from the engine and update the ribbon and panes.</summary>
        public static async Task RefreshStateAsync(string activateId = null)
        {
            var info = await AddIn.Engine.CallObjectAsync("project_info").ConfigureAwait(false);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                AddIn.State.Load(info, activateId);
                AddIn.RaiseChanged();
                Ribbon.Invalidate();
            });
        }

        private static Dictionary<string, object> RequireDataset()
        {
            var active = AddIn.State.Active;
            if (active != null) return active;
            Info("Select a table in Excel and click Load Selection (or Import File) first.");
            return null;
        }

        private static async Task<ColumnTable> FetchTable(string datasetId, string filterColumn = null)
        {
            var args = P("dataset_id", datasetId, "format", "json_columns", "max_rows", TableIO.MaxSheetRows - 1);
            if (filterColumn != null) args["filter_column"] = filterColumn;
            var export = await AddIn.Engine.CallObjectAsync("export", args).ConfigureAwait(false);
            var path = Json.Str(export, "path");
            try { return ColumnTable.Load(path); }
            finally { try { File.Delete(path); } catch { } }
        }

        /// <summary>Write a dataset's current state to its sheet (one sheet per dataset, refreshed in place).</summary>
        private static void ShowDataset(Dictionary<string, object> described, string status = null)
        {
            var id = Json.Str(described, "dataset_id");
            var name = Json.Str(described, "name");
            Background(status ?? $"CaatMaster: writing {name} to the sheet…",
                () => FetchTable(id),
                table => Sheets.ShowDataset((object)App, id, name, table, Json.Int(described, "rows")));
        }

        // ================================================================ project
        private static bool ConfirmDiscard()
        {
            if (!AddIn.State.Dirty || AddIn.State.Datasets.Count == 0) return true;
            var a = MessageBox.Show($"Save changes to {AddIn.State.ProjectName}?", "CaatMaster", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (a == DialogResult.Cancel) return false;
            if (a == DialogResult.Yes) return SaveProjectSync(false);
            return true;
        }

        public static void NewProject()
        {
            if (!ConfirmDiscard()) return;
            using (var d = new NewProjectDialog())
            {
                if (d.ShowDialog() != DialogResult.OK) return;
                var args = d.Values;
                Background("CaatMaster: new project…", async () =>
                {
                    await AddIn.Engine.CallAsync("new_project", args).ConfigureAwait(false);
                    await RefreshStateAsync().ConfigureAwait(false);
                    return true;
                }, _ => Status(null));
            }
        }

        public static void OpenProject()
        {
            if (!ConfirmDiscard()) return;
            string path;
            using (var dlg = new OpenFileDialog { Title = "Open CaatMaster project", Filter = "CaatMaster projects (*.caat)|*.caat|Exported projects (*.zip;*.json)|*.zip;*.json|All files (*.*)|*.*" })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                path = dlg.FileName;
            }
            Background($"CaatMaster: opening {Path.GetFileName(path)}…", async () =>
            {
                await AddIn.Engine.CallAsync("open_project", P("path", path)).ConfigureAwait(false);
                await RefreshStateAsync().ConfigureAwait(false);
                return true;
            }, _ =>
            {
                TaskPanes.ToggleSteps(true);
                Info($"Opened {AddIn.State.ProjectName}: {AddIn.State.Datasets.Count} dataset(s). Pick one in the Dataset pane and click Show data to bring it into the workbook.");
            });
        }

        public static void SaveProject(bool saveAs) => SaveProjectSync(saveAs);

        private static bool SaveProjectSync(bool saveAs)
        {
            var path = AddIn.State.ProjectPath;
            if (saveAs || string.IsNullOrEmpty(path))
            {
                using (var dlg = new SaveFileDialog { Title = "Save CaatMaster project", Filter = "CaatMaster projects (*.caat)|*.caat", DefaultExt = "caat", FileName = AddIn.State.ProjectName })
                {
                    if (dlg.ShowDialog() != DialogResult.OK) return false;
                    path = dlg.FileName;
                }
            }
            try
            {
                var info = AddIn.Engine.CallObjectAsync("save_project", P("path", path, "active_dataset_id", AddIn.State.ActiveDatasetId)).Result;
                AddIn.State.Load(info, AddIn.State.ActiveDatasetId);
                AddIn.RaiseChanged();
                Ribbon.Invalidate();
                Status($"CaatMaster: saved {Path.GetFileName(path)}");
                return true;
            }
            catch (Exception ex) { ShowError(ex); return false; }
        }

        public static void Parameters()
        {
            Dictionary<string, object> current;
            try { current = Json.Obj(Json.Get(AddIn.Engine.CallObjectAsync("get_parameters").Result, "parameters")); }
            catch (Exception ex) { ShowError(ex); return; }
            using (var d = new ParametersDialog(current))
            {
                if (d.ShowDialog() != DialogResult.OK) return;
                var p = d.Parameters;
                Background("CaatMaster: updating parameters…", async () =>
                {
                    await AddIn.Engine.CallAsync("set_parameters", P("parameters", p)).ConfigureAwait(false);
                    await RefreshStateAsync(AddIn.State.ActiveDatasetId).ConfigureAwait(false);
                    return true;
                }, _ => { });
            }
        }

        // ================================================================ data in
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
                    var answer = MessageBox.Show("Does the first row contain column names?", "CaatMaster", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (answer == DialogResult.Cancel) return;
                    header = answer == DialogResult.Yes;
                }
                bool replace = false;
                var existing = AddIn.State.Datasets.Values.FirstOrDefault(d => Json.Str(d, "name") == name);
                if (existing != null)
                {
                    var steps = Json.Int(existing, "steps");
                    var a = MessageBox.Show($"'{name}' is already in the project{(steps > 0 ? $" with {steps} step(s)" : "")}.\n\nYes: replace its data with this range{(steps > 0 ? " and replay the steps" : "")}.\nNo: load it as a new dataset.",
                        "CaatMaster", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (a == DialogResult.Cancel) return;
                    replace = a == DialogResult.Yes;
                }

                ColumnTable table = TableIO.ReadRange((object)range, header);
                if (table.RowCount == 0) { Info("The selected range has no data rows."); return; }
                var path = Path.Combine(ExchangeFolder, Guid.NewGuid().ToString("N") + ".json");
                table.Save(path);
                var source = P("kind", "excel", "workbook", (string)app.ActiveWorkbook.Name,
                               "sheet", (string)range.Worksheet.Name, "address", (string)range.Address[false, false]);

                Background($"CaatMaster: loading {table.RowCount:N0} rows…",
                    async () =>
                    {
                        var d = await AddIn.Engine.CallObjectAsync("load_table", P("name", name, "path", path, "format", "json_columns", "source", source, "replace", replace)).ConfigureAwait(false);
                        await RefreshStateAsync(Json.Str(d, "dataset_id")).ConfigureAwait(false);
                        return d;
                    },
                    described =>
                    {
                        try { File.Delete(path); } catch { }
                        TaskPanes.ToggleSteps(true);
                        var replayed = Json.Int(described, "replayed_steps");
                        Status($"CaatMaster: {(replace ? "refreshed" : "loaded")} '{Json.Str(described, "name")}' · {Json.Int(described, "rows"):N0} rows{(replayed > 0 ? $" · {replayed} steps replayed" : "")}");
                        if (replayed > 0) ShowDataset(described);
                    });
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public static void ImportFile()
        {
            string path;
            using (var dlg = new OpenFileDialog
            {
                Title = "Import a file into CaatMaster",
                Filter = "Data files (*.csv;*.txt;*.dat;*.xlsx;*.xls;*.xlsm;*.json;*.parquet)|*.csv;*.txt;*.dat;*.xlsx;*.xls;*.xlsm;*.json;*.parquet|All files (*.*)|*.*",
            })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                path = dlg.FileName;
            }
            try
            {
                string sheet = null;
                var sheets = Json.Arr(AddIn.Engine.CallAsync("excel_sheets", P("path", path)).Result).Select(Convert.ToString).ToList();
                if (sheets.Count > 1)
                {
                    using (var pick = new PromptDialog("Choose a worksheet", Path.GetFileName(path), "Worksheet", sheets[0], sheets))
                    {
                        if (pick.ShowDialog() != DialogResult.OK) return;
                        sheet = pick.Value;
                    }
                }
                else if (sheets.Count == 1) sheet = sheets[0];
                Background($"CaatMaster: reading {Path.GetFileName(path)}…",
                    async () =>
                    {
                        var d = await AddIn.Engine.CallObjectAsync("import_file", P("path", path, "sheet", sheet)).ConfigureAwait(false);
                        await RefreshStateAsync(Json.Str(d, "dataset_id")).ConfigureAwait(false);
                        return d;
                    },
                    described =>
                    {
                        TaskPanes.ToggleSteps(true);
                        var rows = Json.Int(described, "rows");
                        if (rows < TableIO.MaxSheetRows - 1 &&
                            MessageBox.Show($"Imported {rows:N0} rows. Show them in a sheet now?", "CaatMaster", MessageBoxButtons.YesNo) == DialogResult.Yes)
                            ShowDataset(described);
                    });
            }
            catch (Exception ex) { ShowError(ex); }
        }

        // ================================================================ datasets
        public static void ShowActiveDataset()
        {
            var ds = RequireDataset();
            if (ds != null) ShowDataset(ds);
        }

        public static void RenameDataset()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            using (var d = new PromptDialog("Rename dataset", "", "Name", Json.Str(ds, "name")))
            {
                if (d.ShowDialog() != DialogResult.OK || d.Value.Length == 0) return;
                var id = Json.Str(ds, "dataset_id");
                var name = d.Value;
                Background("CaatMaster: renaming…", async () =>
                {
                    await AddIn.Engine.CallAsync("rename_dataset", P("dataset_id", id, "name", name)).ConfigureAwait(false);
                    await RefreshStateAsync(id).ConfigureAwait(false);
                    return true;
                }, _ => { });
            }
        }

        public static void DuplicateDataset()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: duplicating…", async () =>
            {
                var d = await AddIn.Engine.CallObjectAsync("duplicate_dataset", P("dataset_id", id)).ConfigureAwait(false);
                await RefreshStateAsync(Json.Str(d, "dataset_id")).ConfigureAwait(false);
                return true;
            }, _ => { });
        }

        public static void DeleteDataset()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            if (MessageBox.Show($"Remove '{Json.Str(ds, "name")}' and its steps from the project? Sheets in the workbook are not touched.", "CaatMaster",
                MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) != DialogResult.OK) return;
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: removing…", async () =>
            {
                await AddIn.Engine.CallAsync("drop", P("dataset_id", id)).ConfigureAwait(false);
                await RefreshStateAsync().ConfigureAwait(false);
                return true;
            }, _ => Sheets.Forget(id));
        }

        public static void RefreshFromSource()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            var src = Json.Obj(Json.Get(ds, "source"));
            if (src != null && Json.Str(src, "kind") == "excel")
            {
                Info($"This dataset came from {Json.Str(src, "sheet")}!{Json.Str(src, "address")}. Select the updated range and click Load Selection, then choose Yes to replace the data and replay the steps.");
                return;
            }
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: re-reading the source file…", async () =>
            {
                var d = await AddIn.Engine.CallObjectAsync("refresh_from_source", P("dataset_id", id)).ConfigureAwait(false);
                await RefreshStateAsync(id).ConfigureAwait(false);
                return d;
            }, d => ShowDataset(d));
        }

        public static void ExportDatasetFile()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            string path;
            using (var dlg = new SaveFileDialog { Title = "Save the full dataset", FileName = Json.Str(ds, "name"), Filter = "CSV (*.csv)|*.csv|Excel workbook (*.xlsx)|*.xlsx|Parquet (*.parquet)|*.parquet|JSON (*.json)|*.json" })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                path = dlg.FileName;
            }
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: exporting…", () => AddIn.Engine.CallObjectAsync("export_file", P("dataset_id", id, "path", path)),
                r => Status($"CaatMaster: saved {Json.Int(r, "rows"):N0} rows to {Path.GetFileName(path)}"));
        }

        // ================================================================ operations
        public static void FindOperation(string category = null)
        {
            if (RequireDataset() == null) return;
            string op;
            using (var picker = new OperationPicker(category))
            {
                if (picker.ShowDialog() != DialogResult.OK) return;
                op = picker.OperationId;
            }
            RunOperation(op);
        }

        /// <summary>Open the operation dialog (optionally pre-filled, e.g. by the AI).
        /// Returns true when the operation was applied.</summary>
        public static bool RunOperation(string operationId, Dictionary<string, object> preset = null)
        {
            try
            {
                var ds = RequireDataset();
                if (ds == null) return false;
                if (operationId == "sql_query") { Sql(); return false; }
                var id = Json.Str(ds, "dataset_id");
                Status("CaatMaster: preparing…");
                var form = AddIn.Engine.CallObjectAsync("operation_form", P("dataset_id", id, "operation_id", operationId)).Result;
                Status(null);
                Dictionary<string, object> result;
                using (var dlg = new OperationDialog(form, id, Json.Str(ds, "name"), Json.Int(ds, "rows"), Json.Int(ds, "steps"), preset))
                {
                    if (dlg.ShowDialog() != DialogResult.OK) return false;
                    result = dlg.Result;
                }
                var newId = Json.Str(result, "dataset_id");
                bool hasReport = !Json.Bool(result, "created_dataset") && newId == id &&
                                 (AddIn.Operations?.Any(o => Json.Str(o, "id") == operationId && (Json.Str(o, "category") == "audit" || Json.Str(o, "category") == "financial" || Json.Str(o, "category") == "ml")) ?? false);
                Background("CaatMaster: updating…", async () =>
                {
                    await RefreshStateAsync(newId).ConfigureAwait(false);
                    return true;
                }, _ =>
                {
                    ShowDataset(result);
                    if (hasReport) OpenStepReport(newId, Json.Int(result, "steps"), quiet: true);
                });
                return true;
            }
            catch (Exception ex) { Status(null); ShowError(ex); return false; }
        }

        public static void OpenStepReport(string datasetId, int step, bool quiet = false)
        {
            Task.Run(async () =>
            {
                Dictionary<string, object> rep = null; Exception err = null;
                try { rep = await AddIn.Engine.CallObjectAsync("step_report", P("dataset_id", datasetId, "step", step)).ConfigureAwait(false); }
                catch (Exception ex) { err = ex; }
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (err != null) { if (!quiet) ShowError(err); return; }
                    using (var f = new ReportForm(rep, () => Sheets.WriteReport((object)App, rep))) f.ShowDialog();
                });
            });
        }

        public static void StepAction(string method, string datasetId, int step, string key, object value)
        {
            var args = P("dataset_id", datasetId, "step", step);
            if (key != null) args[key] = value;
            Background("CaatMaster: replaying steps…", async () =>
            {
                var d = await AddIn.Engine.CallObjectAsync(method, args).ConfigureAwait(false);
                await RefreshStateAsync(datasetId).ConfigureAwait(false);
                return d;
            }, d => ShowDataset(d));
        }

        public static void Undo()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            var id = Json.Str(ds, "dataset_id");
            Background("CaatMaster: undoing last step…", async () =>
            {
                var d = await AddIn.Engine.CallObjectAsync("undo", P("dataset_id", id)).ConfigureAwait(false);
                await RefreshStateAsync(id).ConfigureAwait(false);
                return d;
            }, d => ShowDataset(d));
        }

        // ================================================================ SQL
        public static void Sql()
        {
            try
            {
                if (AddIn.State.Datasets.Count == 0) { RequireDataset(); return; }
                var tables = Json.Objects(AddIn.Engine.CallAsync("sql_schema").Result).Select(t => Json.Str(t, "table")).ToList();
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
                        var d = await AddIn.Engine.CallObjectAsync("sql", P("query", query, "name", "SQL_result", "preview_rows", 0)).ConfigureAwait(false);
                        await RefreshStateAsync(Json.Str(d, "dataset_id")).ConfigureAwait(false);
                        return d;
                    },
                    d => ShowDataset(d));
            }
            catch (Exception ex) { ShowError(ex); }
        }

        // ================================================================ results
        public static void Charts()
        {
            var ds = RequireDataset();
            if (ds == null) return;
            try
            {
                var types = Json.Objects(AddIn.Engine.CallAsync("chart_types").Result).ToList();
                using (var d = new ChartDialog(Json.Str(ds, "dataset_id"), Json.Str(ds, "name"), types, Json.Objects(Json.Get(ds, "columns"))))
                {
                    if (d.ShowDialog() != DialogResult.OK) return;
                    if (d.Pin)
                        Fire("chart", "dataset_id", Json.Str(ds, "dataset_id"), "chart_type", d.ChartType, "params", d.Params, "title", d.ChartTitle, "pin", true);
                    InsertPicture(d.ImagePath);
                    if (d.Pin) AddIn.State.Dirty = true;
                }
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public static void InsertPicture(string path)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { Sheets.InsertPicture((object)App, path, 560, 320); }
                catch (Exception ex) { ShowError(ex); }
            });
        }

        public static void Findings()
        {
            List<Dictionary<string, object>> items;
            try { items = Json.Objects(AddIn.Engine.CallAsync("findings").Result).ToList(); }
            catch (Exception ex) { ShowError(ex); return; }
            using (var d = new FindingsDialog(items))
            {
                if (d.ShowDialog() != DialogResult.OK) return;
                if (d.Choice == "sheet") { Sheets.WriteFindings((object)App, items); return; }
                var f = d.Selected;
                if (d.Choice == "report") { OpenStepReport(Json.Str(f, "datasetId"), Json.Int(f, "step")); return; }
                var id = Json.Str(f, "datasetId");
                var col = Json.Str(f, "column");
                Background("CaatMaster: fetching flagged rows…", () => FetchTable(id, col),
                    t => Sheets.ShowTable((object)App, $"{Json.Str(f, "dataset")} {col}", t));
            }
        }

        public static void ExportReport()
        {
            if (AddIn.State.Datasets.Count == 0) { RequireDataset(); return; }
            using (var d = new ReportExportDialog(AddIn.State.ProjectName))
            {
                if (d.ShowDialog() != DialogResult.OK) return;
                string path;
                using (var save = new SaveFileDialog
                {
                    Title = "Save the engagement report", FileName = AddIn.State.ProjectName + " report",
                    Filter = d.Format == "xlsx" ? "Excel workbook (*.xlsx)|*.xlsx" : "Web page (*.html)|*.html", DefaultExt = d.Format,
                })
                {
                    if (save.ShowDialog() != DialogResult.OK) return;
                    path = save.FileName;
                }
                var args = P("path", path, "title", d.ReportTitle, "author", d.Author, "sections", d.Included);
                Background("CaatMaster: building the report…", () => AddIn.Engine.CallObjectAsync("export_report", args), r =>
                {
                    try { Process.Start(Json.Str(r, "path")); } catch { Info("Report saved: " + Json.Str(r, "path")); }
                });
            }
        }

        // ================================================================ AI
        public static void AiProviders()
        {
            using (var d = new AiProvidersDialog()) d.ShowDialog();
        }

        public static void CreateAiDataset(string proposalId, string name)
        {
            Background("CaatMaster: creating dataset…", async () =>
            {
                var d = await AddIn.Engine.CallObjectAsync("ai_create_dataset", P("proposal_id", proposalId, "name", name)).ConfigureAwait(false);
                await RefreshStateAsync(Json.Str(d, "dataset_id")).ConfigureAwait(false);
                return d;
            }, d => ShowDataset(d));
        }

        // ================================================================ output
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
                Info(converted == 0 ? "No CAAT formulas found in this workbook." : $"Converted {converted:N0} CAAT formula cell(s) to values.");
            }
            catch (Exception ex) { ShowError(ex); }
        }
    }
}
