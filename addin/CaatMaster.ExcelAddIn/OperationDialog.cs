using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// One dialog for every engine operation. The form comes from the engine
    /// (services/operation_forms.py: column pickers, condition builders,
    /// column-role mappings for IFRS/IAS, SoD conflict tables...), the preview
    /// re-runs the real operation as you type, and Apply records it as a step
    /// or creates a new dataset. Same behaviour as the desktop app.
    /// </summary>
    internal sealed class OperationDialog : Form
    {
        private sealed class Field
        {
            public Dictionary<string, object> Spec;
            public string Key => Json.Str(Spec, "key");
            public string Kind => Json.Str(Spec, "kind");
            public Func<object> Get;
        }

        private readonly string _datasetId, _opId;
        private readonly Dictionary<string, object> _form;
        private readonly List<string> _columns;
        private readonly Dictionary<string, string> _dtypes;
        private readonly List<Field> _fields = new List<Field>();
        private readonly bool _aiOp, _datasetOp;
        private bool _aiPreviewed;
        private int _seq;

        private readonly Timer _timer = new Timer { Interval = 350 };
        private readonly FlowLayoutPanel _formPanel = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true, Padding = new Padding(20, 14, 14, 20), BackColor = Ui.Surface };
        private readonly DataGridView _grid = new DataGridView { Dock = DockStyle.Fill, VirtualMode = false };
        private readonly ReportView _report = new ReportView { Dock = DockStyle.Fill };
        private readonly Banner _error = new Banner("", Ui.DangerSoft, Ui.Danger) { Visible = false };
        private readonly Label _hint = Ui.Label("", Ui.Body, Ui.Text2, wrap: true, maxWidth: 560);
        private readonly FlowLayoutPanel _chips = new FlowLayoutPanel { AutoSize = true, WrapContents = false, BackColor = Ui.Surface, Margin = new Padding(0) };
        private readonly FlatButton _tabReport = new FlatButton("Report", ButtonKind.Soft);
        private readonly FlatButton _tabData = new FlatButton("Data", ButtonKind.Ghost);
        private readonly FlatButton _aiPreview = new FlatButton("Preview on 10 rows", ButtonKind.Soft);
        private readonly RadioButton _asStep = new RadioButton { Text = "Add as step", AutoSize = true, Checked = true, BackColor = Ui.Surface2 };
        private readonly RadioButton _asNew = new RadioButton { Text = "New dataset", AutoSize = true, BackColor = Ui.Surface2 };
        private readonly TextBox _newName = Ui.TextBox("", "New dataset name");
        private readonly FlatButton _apply = new FlatButton("Apply", ButtonKind.Primary);
        private readonly Footer _footer = new Footer();
        private bool _showReport = true;

        public Dictionary<string, object> Result { get; private set; }

        public OperationDialog(Dictionary<string, object> form, string datasetId, string datasetName, int rows, int steps,
                               Dictionary<string, object> preset = null)
        {
            _form = form;
            _datasetId = datasetId;
            _opId = Json.Str(form, "id");
            var cols = Json.Objects(Json.Get(form, "columns")).ToList();
            _columns = cols.Select(c => Json.Str(c, "name")).ToList();
            _dtypes = cols.ToDictionary(c => Json.Str(c, "name"), c => Json.Str(c, "dtype"));
            _aiOp = Json.Str(form, "kind") == "ai";
            _datasetOp = Json.Str(form, "kind") == "dataset";

            Ui.StyleForm(this, Json.Str(form, "name"), new Size(1120, 700));
            KeyPreview = true;

            // ---- header
            var head = new Panel { Dock = DockStyle.Top, Height = 66, BackColor = Ui.Surface };
            var title = Ui.Label(Json.Str(form, "name"), Ui.Title); title.Location = new Point(20, 10);
            var sub = Ui.Label($"{Json.Str(form, "categoryLabel")}  ·  {datasetName}  ·  {rows:N0} rows", Ui.Small, Ui.Muted); sub.Location = new Point(22, 40);
            head.Controls.Add(title); head.Controls.Add(sub);
            head.Paint += (s, e) => { using (var p = new Pen(Ui.Border)) e.Graphics.DrawLine(p, 0, head.Height - 1, head.Width, head.Height - 1); };

            // ---- form (left)
            var left = new Panel { Dock = DockStyle.Left, Width = 420, BackColor = Ui.Surface };
            left.Paint += (s, e) => { using (var p = new Pen(Ui.Border)) e.Graphics.DrawLine(p, left.Width - 1, 0, left.Width - 1, left.Height); };
            left.Controls.Add(_formPanel);
            var desc = Json.Str(form, "description");
            if (desc.Length > 0) _formPanel.Controls.Add(new Label { Text = desc, Font = Ui.Body, ForeColor = Ui.Text2, AutoSize = true, MaximumSize = new Size(370, 0), Margin = new Padding(0, 0, 0, 14) });
            foreach (var spec in Json.Objects(Json.Get(form, "fields"))) AddField(spec, preset);
            if (_fields.Count == 0) _formPanel.Controls.Add(Ui.Label("This operation has no settings.", Ui.Body, Ui.Muted));
            WireRightColumns();

            // ---- preview (right)
            var right = new Panel { Dock = DockStyle.Fill, Padding = new Padding(18, 12, 18, 10), BackColor = Ui.Surface };
            var bar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 40, WrapContents = false, BackColor = Ui.Surface };
            bar.Controls.Add(_tabReport); bar.Controls.Add(_tabData);
            var live = Ui.Label(_aiOp ? "Preview · each row is one AI call" : "Live preview", Ui.Heading); live.Margin = new Padding(6, 7, 10, 0);
            bar.Controls.Add(live);
            _chips.Margin = new Padding(4, 6, 0, 0);
            bar.Controls.Add(_chips);
            bar.Controls.Add(_aiPreview);
            _aiPreview.Visible = _aiOp;
            _tabReport.Visible = _tabData.Visible = false;
            _tabReport.Click += (s, e) => { _showReport = true; SyncTabs(); };
            _tabData.Click += (s, e) => { _showReport = false; SyncTabs(); };
            _aiPreview.Click += (s, e) => { _aiPreviewed = true; RunPreview(); };
            Ui.StyleGrid(_grid);
            _grid.CellFormatting += GridFormatting;
            var body = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Surface, Padding = new Padding(0, 8, 0, 0) };
            body.Controls.Add(_grid);
            body.Controls.Add(_report);
            body.Controls.Add(_hint);
            body.Controls.Add(_error);
            _hint.Visible = _aiOp;
            _hint.Text = "AI operations call your AI provider once per row, so the preview only runs when you ask for it.";
            right.Controls.Add(body);
            right.Controls.Add(bar);
            _report.Visible = false;

            // ---- footer
            _footer.Add(_apply);
            var cancel = _footer.Add(new FlatButton("Cancel"));
            cancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };
            _newName.Width = 200;
            _newName.Margin = new Padding(6, 4, 0, 0);
            var output = new FlowLayoutPanel { Dock = DockStyle.Left, AutoSize = true, WrapContents = false, Padding = new Padding(16, 14, 0, 0), BackColor = Ui.Surface2 };
            if (!_datasetOp) { output.Controls.Add(_asStep); output.Controls.Add(_asNew); }
            output.Controls.Add(_newName);
            _footer.Controls.Add(output);
            _footer.Note.Visible = false;
            bool defaultNew = Json.Bool(form, "defaultNewDataset");
            _asNew.Checked = defaultNew; _asStep.Checked = !defaultNew;
            Action syncOutput = () =>
            {
                bool newDs = _datasetOp || _asNew.Checked;
                _newName.Visible = newDs;
                _apply.Text = newDs ? "Create dataset" : $"Apply as step {steps + 1}";
            };
            _asNew.CheckedChanged += (s, e) => syncOutput();
            syncOutput();
            _apply.Click += (s, e) => Apply();

            Controls.Add(right);
            Controls.Add(left);
            Controls.Add(head);
            Controls.Add(_footer);
            AcceptButton = _apply;
            CancelButton = cancel;

            _timer.Tick += (s, e) => { _timer.Stop(); RunPreview(); };
            Shown += (s, e) => Changed();
            FormClosed += (s, e) => _timer.Dispose();
        }

        // ================================================================ fields
        private void Changed()
        {
            if (_aiOp && !_aiPreviewed) return;
            _timer.Stop();
            _timer.Start();
        }

        private string GuessColumn(Dictionary<string, object> spec)
        {
            var text = (Json.Str(spec, "key") + " " + Json.Str(spec, "label")).ToLowerInvariant();
            var cat = Json.Str(_form, "category");
            Func<string, bool> isNum = c => { var t = _dtypes[c]; return t.StartsWith("Float") || t.StartsWith("Int") || t.StartsWith("UInt") || t.StartsWith("Decimal"); };
            Func<string, bool> isDate = c => _dtypes[c].StartsWith("Date");
            Func<string, bool> isText = c => _dtypes[c] == "String" || _dtypes[c].StartsWith("Utf8") || _dtypes[c].StartsWith("Categorical");
            Func<string, bool> want;
            if (System.Text.RegularExpressions.Regex.IsMatch(text, "text|name|description|label|category|user|role|action|status") || cat == "text" || cat == "ai") want = isText;
            else if (text.Contains("date") || text.Contains("time") || text.Contains("period") || cat == "datetime") want = isDate;
            else if (System.Text.RegularExpressions.Regex.IsMatch(text, "amount|value|number|numeric|target|score|debit|credit|revenue|cost") || cat == "math" || cat == "statistics" || cat == "ml") want = isNum;
            else want = c => true;
            return _columns.FirstOrDefault(want) ?? _columns.FirstOrDefault() ?? "";
        }

        private Label FieldLabel(Dictionary<string, object> spec)
        {
            var l = Ui.Label(Json.Str(spec, "label") + (Json.Bool(spec, "required") ? "" : "   optional"), Ui.Strong);
            l.Margin = new Padding(0, 8, 0, 4);
            return l;
        }

        private void AddField(Dictionary<string, object> spec, Dictionary<string, object> preset)
        {
            var f = new Field { Spec = spec };
            var key = f.Key;
            var kind = f.Kind;
            var required = Json.Bool(spec, "required");
            object def = preset != null && preset.ContainsKey(key) ? preset[key] : Json.Get(spec, "default");
            var options = Json.Arr(Json.Get(spec, "options")).Select(o => Convert.ToString(o, CultureInfo.InvariantCulture)).ToList();
            const int W = 368;
            Control editor;

            if (kind != "bool") _formPanel.Controls.Add(FieldLabel(spec));

            if (kind == "column" || kind == "rightColumn" || kind == "dataset" || kind == "select")
            {
                List<string> items = kind == "column" ? _columns.ToList()
                    : kind == "dataset" ? Json.Arr(Json.Get(_form, "other_datasets")).Select(Convert.ToString).ToList()
                    : kind == "select" ? options : new List<string>();
                if (!required && (kind == "column" || kind == "rightColumn")) items.Insert(0, "(none)");
                var initial = def as string;
                if (string.IsNullOrEmpty(initial) && kind == "column" && required) initial = GuessColumn(spec);
                var cb = Ui.Combo(items, initial);
                cb.Width = W;
                cb.Tag = kind;
                cb.SelectedIndexChanged += (s, e) => Changed();
                f.Get = () => { var v = cb.SelectedItem as string; return v == "(none)" ? null : v; };
                editor = cb;
            }
            else if (kind == "columns" || kind == "datasets" || kind == "multiselect")
            {
                var items = kind == "columns" ? _columns : kind == "datasets" ? Json.Arr(Json.Get(_form, "other_datasets")).Select(Convert.ToString).ToList() : options;
                var list = new CheckedListBox { Width = W, Height = Math.Min(160, 22 + 18 * Math.Max(3, items.Count)), CheckOnClick = true, BorderStyle = BorderStyle.FixedSingle, IntegralHeight = false };
                var initial = new HashSet<string>(Json.Arr(def).Select(Convert.ToString));
                if (initial.Count == 0 && required && kind == "columns")
                {
                    var k = key.ToLowerInvariant();
                    var pick = (k.Contains("group") || k.Contains("key") || k == "columns" || k.Contains("check"))
                        ? _columns.FirstOrDefault(c => _dtypes[c] == "String") : GuessColumn(spec);
                    if (!string.IsNullOrEmpty(pick)) initial.Add(pick);
                }
                foreach (var i in items) list.Items.Add(i, initial.Contains(i));
                list.ItemCheck += (s, e) => BeginInvoke((Action)Changed);
                f.Get = () => list.CheckedItems.Cast<object>().Select(o => (object)o.ToString()).ToList();
                editor = list;
            }
            else if (kind == "bool")
            {
                var chk = new CheckBox { Text = Json.Str(spec, "label"), Checked = def is bool b && b, AutoSize = true, Margin = new Padding(0, 10, 0, 4) };
                chk.CheckedChanged += (s, e) => Changed();
                f.Get = () => chk.Checked;
                editor = chk;
            }
            else if (kind == "longtext" || kind == "json")
            {
                var tb = Ui.TextBox(def == null ? "" : def as string ?? Json.Serialize(def), kind == "json" ? "JSON" : Json.Str(spec, "placeholder"), multiline: true, mono: true);
                tb.Width = W; tb.Height = 96;
                tb.TextChanged += (s, e) => Changed();
                f.Get = () => tb.Text.Trim().Length == 0 ? null : tb.Text;
                editor = tb;
            }
            else if (kind == "conditions" || kind == "renames" || kind == "mapping" || kind == "conflicts")
            {
                editor = RowsEditor(f, spec, kind, def, options, W);
            }
            else if (kind == "roles")
            {
                var panel = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Width = W, BackColor = Ui.Surface2, Padding = new Padding(8, 6, 8, 6) };
                panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 168));
                panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
                var initial = Json.Obj(def) ?? new Dictionary<string, object>();
                var combos = new Dictionary<string, ComboBox>();
                foreach (var role in Json.Objects(Json.Get(spec, "roles")))
                {
                    var lbl = Ui.Label(Json.Str(role, "label") + (Json.Bool(role, "required") ? "" : " (optional)"), Ui.Small, Ui.Text, wrap: true, maxWidth: 164);
                    lbl.Margin = new Padding(0, 6, 4, 4);
                    var help = Json.Str(role, "help");
                    if (help.Length > 0) new ToolTip().SetToolTip(lbl, help);
                    var items = new List<string> { "(none)" }; items.AddRange(_columns);
                    var cb = Ui.Combo(items, initial.ContainsKey(Json.Str(role, "key")) ? Convert.ToString(initial[Json.Str(role, "key")]) : "(none)");
                    cb.Width = 176;
                    cb.SelectedIndexChanged += (s, e) => Changed();
                    combos[Json.Str(role, "key")] = cb;
                    panel.Controls.Add(lbl); panel.Controls.Add(cb);
                }
                f.Get = () => combos.Where(kv => (kv.Value.SelectedItem as string) != "(none)")
                                    .ToDictionary(kv => kv.Key, kv => (object)(kv.Value.SelectedItem as string));
                editor = panel;
            }
            else if (kind == "numbermap")
            {
                var panel = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Width = W };
                panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 230));
                panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
                var initial = Json.Obj(def) ?? new Dictionary<string, object>();
                var boxes = new Dictionary<string, TextBox>();
                foreach (var item in Json.Objects(Json.Get(spec, "items")))
                {
                    var k = Json.Str(item, "key");
                    var lbl = Ui.Label(Json.Str(item, "label"), Ui.Small, Ui.Text2); lbl.Margin = new Padding(0, 7, 4, 4);
                    var tb = Ui.TextBox(Convert.ToString(initial.ContainsKey(k) ? initial[k] : Json.Get(item, "default"), CultureInfo.InvariantCulture));
                    tb.Width = 110;
                    tb.TextChanged += (s, e) => Changed();
                    boxes[k] = tb;
                    panel.Controls.Add(lbl); panel.Controls.Add(tb);
                }
                f.Get = () => boxes.ToDictionary(kv => kv.Key, kv => (object)kv.Value.Text.Trim());
                editor = panel;
            }
            else
            {
                string text = def == null ? "" : def is object[] arr ? string.Join(", ", arr.Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)))
                    : Convert.ToString(def, CultureInfo.InvariantCulture);
                var cue = Json.Str(spec, "placeholder");
                if (cue.Length == 0) cue = kind == "tags" ? "Values, separated by commas" : kind == "numbers" ? "e.g. 0, 100, 1000" : kind == "int" ? "Whole number" : kind == "float" ? "Number" : "";
                var tb = Ui.TextBox(text, cue);
                tb.Width = kind == "int" || kind == "float" ? 160 : W;
                tb.TextChanged += (s, e) => Changed();
                f.Get = () => tb.Text.Trim().Length == 0 ? null : tb.Text;
                editor = tb;
            }
            editor.Margin = new Padding(0, 0, 0, 2);
            _formPanel.Controls.Add(editor);
            var helpText = Json.Str(spec, "help");
            if (helpText.Length > 0) _formPanel.Controls.Add(new Label { Text = helpText, Font = Ui.Small, ForeColor = Ui.Muted, AutoSize = true, MaximumSize = new Size(W, 0), Margin = new Padding(0, 2, 0, 6) });
            _fields.Add(f);
        }

        /// <summary>Row editors: conditions, renames, value mappings, SoD conflicts.</summary>
        private Control RowsEditor(Field f, Dictionary<string, object> spec, string kind, object def, List<string> options, int width)
        {
            var host = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false, Width = width };
            var g = new DataGridView { Width = width, Height = 150 };
            Ui.StyleGrid(g, readOnly: false);
            g.EditMode = DataGridViewEditMode.EditOnEnter;
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            Func<string, IEnumerable<string>, DataGridViewComboBoxColumn> comboCol = (name, items) =>
            {
                var c = new DataGridViewComboBoxColumn { HeaderText = name, Name = name, FlatStyle = FlatStyle.Flat, DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton };
                foreach (var i in items) c.Items.Add(i);
                return c;
            };
            string[] keys;
            if (kind == "conditions")
            {
                g.Columns.Add(comboCol("Column", _columns));
                g.Columns.Add(comboCol("Operator", options.Count > 0 ? options : new List<string> { "==", "!=", ">", ">=", "<", "<=" }));
                g.Columns.Add("Value", "Value");
                keys = new[] { "column", "operator", "value" };
                g.Rows.Add(GuessColumn(spec), "==", "");
            }
            else if (kind == "renames")
            {
                g.Columns.Add(comboCol("Column", _columns));
                g.Columns.Add("New name", "New name");
                keys = new[] { "old_name", "new_name" };
            }
            else if (kind == "mapping")
            {
                g.Columns.Add("From", "When value is");
                if (options.Count > 0) g.Columns.Add(comboCol("To", options)); else g.Columns.Add("To", "Replace with");
                keys = new[] { "from", "to" };
                var src = Json.Str(spec, "fromValuesOf");
                if (src.Length > 0)
                {
                    var fill = new FlatButton("Fill from the category column's values", ButtonKind.Soft);
                    fill.Click += async (s, e) =>
                    {
                        var col = _fields.FirstOrDefault(x => x.Key == src)?.Get() as string;
                        if (string.IsNullOrEmpty(col)) return;
                        try
                        {
                            var vals = Json.Arr(await AddIn.Engine.CallAsync("column_values", Commands.P("dataset_id", _datasetId, "column", col, "limit", 60)));
                            g.Rows.Clear();
                            foreach (var v in vals) g.Rows.Add(Convert.ToString(v), options.FirstOrDefault() ?? "");
                            Changed();
                        }
                        catch (Exception ex) { MessageBox.Show(this, ex.InnerException?.Message ?? ex.Message, Text); }
                    };
                    host.Controls.Add(fill);
                }
            }
            else
            {
                var templates = Json.Obj(Json.Get(spec, "templates"));
                if (templates != null)
                {
                    var bar = new FlowLayoutPanel { AutoSize = true, Width = width, Margin = new Padding(0, 0, 0, 4) };
                    bar.Controls.Add(Ui.Label("Templates:", Ui.Small, Ui.Muted));
                    foreach (var kv in templates)
                    {
                        var pairs = Json.Arr(kv.Value);
                        var b = new FlatButton(kv.Key, ButtonKind.Soft) { MinimumSize = new Size(0, 26) };
                        b.Click += (s, e) =>
                        {
                            g.Rows.Clear();
                            foreach (var p in pairs) { var a = Json.Arr(p); g.Rows.Add(a.Length > 0 ? a[0] : "", a.Length > 1 ? a[1] : "", a.Length > 2 ? a[2] : "", "High"); }
                            Changed();
                        };
                        bar.Controls.Add(b);
                    }
                    host.Controls.Add(bar);
                }
                g.Columns.Add("A", "Role A"); g.Columns.Add("B", "Role B"); g.Columns.Add("C", "Role C");
                g.Columns.Add(comboCol("Severity", new[] { "Critical", "High", "Medium", "Low" }));
                keys = new[] { "a", "b", "c", "severity" };
            }
            // existing values (preset from the AI or a default)
            foreach (var r in Json.Objects(def))
                g.Rows.Add(keys.Select(k => (object)Convert.ToString(Json.Get(r, k) is object[] arr ? string.Join(", ", arr) : Json.Get(r, k), CultureInfo.InvariantCulture)).ToArray());
            if (Json.Obj(def) != null && kind == "mapping")
                foreach (var kv in Json.Obj(def)) g.Rows.Add(kv.Key, Convert.ToString(kv.Value));

            g.CurrentCellDirtyStateChanged += (s, e) => { if (g.IsCurrentCellDirty) g.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            g.CellValueChanged += (s, e) => Changed();
            g.RowsRemoved += (s, e) => Changed();
            g.DataError += (s, e) => e.ThrowException = false;
            f.Get = () =>
            {
                var rows = new List<object>();
                foreach (DataGridViewRow row in g.Rows)
                {
                    if (row.IsNewRow) continue;
                    var d = new Dictionary<string, object>();
                    for (int i = 0; i < keys.Length; i++) d[keys[i]] = Convert.ToString(row.Cells[i].Value ?? "");
                    if (keys.All(k => (string)d[k] == "" || k == "severity" || k == "operator")) continue;
                    if (kind == "conditions" && (string)d["operator"] == "") d["operator"] = "==";
                    if (kind == "conditions")
                    {
                        double num;
                        var raw = (string)d["value"];
                        if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out num) && !raw.Contains(",")) d["value"] = num;
                    }
                    rows.Add(d);
                }
                return rows;
            };
            host.Controls.Add(g);
            return host;
        }

        private void WireRightColumns()
        {
            var datasetCombo = _formPanel.Controls.OfType<ComboBox>().FirstOrDefault(c => (string)c.Tag == "dataset");
            var rights = _formPanel.Controls.OfType<ComboBox>().Where(c => (string)c.Tag == "rightColumn").ToList();
            if (datasetCombo == null || rights.Count == 0) return;
            var map = Json.Obj(Json.Get(_form, "dataset_columns")) ?? new Dictionary<string, object>();
            Action refill = () =>
            {
                var cols = Json.Arr(Json.Get(map, datasetCombo.SelectedItem as string ?? "")).Select(Convert.ToString).ToList();
                foreach (var cb in rights)
                {
                    var keep = cb.SelectedItem as string;
                    cb.Items.Clear();
                    foreach (var c in cols) cb.Items.Add(c);
                    var match = cols.Contains(keep) ? keep : cols.FirstOrDefault(c => _columns.Contains(c)) ?? cols.FirstOrDefault();
                    if (match != null) cb.SelectedItem = match;
                }
            };
            datasetCombo.SelectedIndexChanged += (s, e) => refill();
            refill();
        }

        private Dictionary<string, object> Values()
        {
            var d = new Dictionary<string, object>();
            foreach (var f in _fields)
            {
                var v = f.Get();
                if (v != null) d[f.Key] = v;
            }
            return d;
        }

        // ================================================================ preview
        private void RunPreview()
        {
            if (_aiOp && !_aiPreviewed) return;
            var seq = ++_seq;
            var values = Values();
            Task.Run(async () =>
            {
                Dictionary<string, object> r;
                try
                {
                    r = await AddIn.Engine.CallObjectAsync("preview_operation",
                        Commands.P("dataset_id", _datasetId, "operation_id", _opId, "values", values, "max_rows", 200)).ConfigureAwait(false);
                }
                catch (Exception ex) { r = new Dictionary<string, object> { ["error"] = ex.InnerException?.Message ?? ex.Message }; }
                if (IsDisposed) return;
                try { BeginInvoke((Action)(() => { if (seq == _seq && !IsDisposed) ShowPreview(r); })); } catch (InvalidOperationException) { }
            });
        }

        private HashSet<string> _newCols = new HashSet<string>();

        private void ShowPreview(Dictionary<string, object> r)
        {
            var error = Json.Str(r, "error");
            _chips.Controls.Clear();
            _hint.Visible = false;
            if (error.Length > 0)
            {
                _error.Visible = true;
                _error.Set(error, Ui.DangerSoft, Ui.Danger);
                _grid.Visible = _report.Visible = false;
                _tabReport.Visible = _tabData.Visible = false;
                _apply.Enabled = false;
                return;
            }
            _error.Visible = false;
            _apply.Enabled = !_aiOp || _aiPreviewed;
            int before = Json.Int(r, "rows_before"), after = Json.Int(r, "rows_after");
            _chips.Controls.Add(new Chip($"{before:N0} → {after:N0} rows", before == after ? Ui.Surface2 : Ui.AccentSoft, before == after ? Ui.Text2 : Ui.AccentText));
            _newCols = new HashSet<string>(Json.Arr(Json.Get(r, "new_columns")).Select(Convert.ToString));
            if (_newCols.Count > 0) _chips.Controls.Add(new Chip($"+ {_newCols.Count} new column{(_newCols.Count == 1 ? "" : "s")}", Ui.SuccessSoft, Ui.Success));
            if (Json.Int(r, "datasets") > 0) _chips.Controls.Add(new Chip($"{Json.Int(r, "datasets")} datasets", Ui.AccentSoft, Ui.AccentText));
            if (Json.Bool(r, "sampled")) _chips.Controls.Add(new Chip($"first {Json.Int(r, "sample_rows"):N0} rows"));
            _chips.Controls.Add(new Chip($"{Json.Int(r, "ms")} ms"));

            _grid.SuspendLayout();
            _grid.Columns.Clear();
            var cols = Json.Objects(Json.Get(r, "columns")).ToList();
            foreach (var c in cols)
            {
                var name = Json.Str(c, "name");
                var col = new DataGridViewTextBoxColumn { Name = name, HeaderText = name, SortMode = DataGridViewColumnSortMode.NotSortable, Width = Math.Min(220, Math.Max(80, 9 * name.Length + 24)) };
                var t = Json.Str(c, "dtype");
                if (t.StartsWith("Float") || t.StartsWith("Int") || t.StartsWith("UInt") || t.StartsWith("Decimal"))
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                if (_newCols.Contains(name))
                {
                    col.HeaderCell.Style.BackColor = Ui.AccentSoft;
                    col.HeaderCell.Style.ForeColor = Ui.AccentText;
                    col.DefaultCellStyle.BackColor = Color.FromArgb(0xF7, 0xF7, 0xFE);
                }
                _grid.Columns.Add(col);
            }
            foreach (var row in Json.Arr(Json.Get(r, "rows")))
                _grid.Rows.Add(Json.Arr(row).Select(v => (object)(v is decimal || v is int || v is double || v is long ? Ui.Fmt(v) : Convert.ToString(v))).ToArray());
            _grid.ResumeLayout();
            if (_newCols.Count > 0 && _grid.Columns.Count > 0)
            {
                var last = _grid.Columns.Cast<DataGridViewColumn>().LastOrDefault(c => _newCols.Contains(c.Name));
                if (last != null) _grid.FirstDisplayedScrollingColumnIndex = Math.Max(0, last.Index - 2);
            }

            var report = Json.Obj(Json.Get(r, "report"));
            _tabReport.Visible = _tabData.Visible = report != null;
            if (report != null) _report.Display(report);
            SyncTabs();
        }

        private void SyncTabs()
        {
            bool hasReport = _tabReport.Visible;
            bool showReport = hasReport && _showReport;
            _report.Visible = showReport;
            _grid.Visible = !showReport;
            _tabReport.Kind = showReport ? ButtonKind.Soft : ButtonKind.Ghost;
            _tabData.Kind = showReport ? ButtonKind.Ghost : ButtonKind.Soft;
            _tabReport.Invalidate(); _tabData.Invalidate();
        }

        private void GridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.Value is string s && (s == "TRUE" || s == "FALSE"))
                e.CellStyle.ForeColor = s == "TRUE" ? Ui.Danger : Ui.Muted;
        }

        // ================================================================ apply
        private void Apply()
        {
            _apply.Enabled = false;
            var values = Values();
            bool asNew = _datasetOp || _asNew.Checked;
            var name = _newName.Text.Trim();
            Cursor = Cursors.WaitCursor;
            Task.Run(async () =>
            {
                try
                {
                    var r = await AddIn.Engine.CallObjectAsync("run_operation", Commands.P("dataset_id", _datasetId, "operation_id", _opId,
                        "values", values, "as_new_dataset", asNew, "new_name", name)).ConfigureAwait(false);
                    BeginInvoke((Action)(() => { Result = r; DialogResult = DialogResult.OK; Close(); }));
                }
                catch (Exception ex)
                {
                    var msg = ex.InnerException?.Message ?? ex.Message;
                    BeginInvoke((Action)(() =>
                    {
                        Cursor = Cursors.Default;
                        _apply.Enabled = true;
                        _error.Visible = true;
                        _error.Set(msg, Ui.DangerSoft, Ui.Danger);
                    }));
                }
            });
        }
    }
}
