using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Base for the add-in's dialogs: header, body, footer.</summary>
    internal class DialogBase : Form
    {
        protected readonly Panel Body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(20, 8, 20, 12), BackColor = Ui.Surface };
        protected readonly Footer Foot = new Footer();

        protected DialogBase(string title, string subtitle, Size size, bool resizable = false)
        {
            Ui.StyleForm(this, title, size, resizable);
            var head = new Panel { Dock = DockStyle.Top, Height = subtitle.Length > 0 ? 64 : 48, BackColor = Ui.Surface };
            var t = Ui.Label(title, Ui.Title); t.Location = new Point(20, 10);
            head.Controls.Add(t);
            if (subtitle.Length > 0) { var s = Ui.Label(subtitle, Ui.Small, Ui.Muted); s.Location = new Point(22, 40); head.Controls.Add(s); }
            Controls.Add(Body);
            Controls.Add(head);
            Controls.Add(Foot);
        }

        protected FlatButton Primary(string text, Action onClick)
        {
            var b = Foot.Add(new FlatButton(text, ButtonKind.Primary));
            b.Click += (s, e) => onClick();
            AcceptButton = b;
            return b;
        }

        protected FlatButton Cancel(string text = "Cancel")
        {
            var b = Foot.Add(new FlatButton(text));
            b.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };
            CancelButton = b;
            return b;
        }

        protected void Ok() { DialogResult = DialogResult.OK; Close(); }

        protected static Label Caption(string text, int y) { var l = Ui.Label(text, Ui.Strong); l.Location = new Point(0, y); return l; }
    }

    /// <summary>Text prompt or a choice from a list.</summary>
    internal sealed class PromptDialog : DialogBase
    {
        private readonly TextBox _text;
        private readonly ComboBox _combo;
        public string Value => _combo != null ? _combo.SelectedItem as string : _text.Text.Trim();

        public PromptDialog(string title, string message, string label, string value, IList<string> choices = null)
            : base(title, message, new Size(480, 210))
        {
            Body.Controls.Add(Caption(label, 4));
            if (choices != null) { _combo = Ui.Combo(choices, value); _combo.SetBounds(0, 28, 436, 28); Body.Controls.Add(_combo); }
            else { _text = Ui.TextBox(value); _text.SetBounds(0, 28, 436, 28); Body.Controls.Add(_text); }
            Primary("OK", Ok);
            Cancel();
        }
    }

    internal sealed class NewProjectDialog : DialogBase
    {
        private readonly TextBox _name = Ui.TextBox("", "e.g. FY2026 GL Audit");
        private readonly TextBox _client = Ui.TextBox("", "e.g. Acme Foods Plc");
        private readonly ComboBox _type = Ui.Combo(new[] { "Financial audit", "Internal audit", "Forensic review", "IT audit", "Compliance review" });
        private readonly ComboBox _phase = Ui.Combo(new[] { "Planning", "Fieldwork", "Review", "Reporting" });
        public Dictionary<string, object> Values => Commands.P("name", _name.Text.Trim(), "client", _client.Text.Trim(),
            "engagement", (_type.SelectedItem as string ?? "").ToLowerInvariant(), "phase", (_phase.SelectedItem as string ?? "").ToLowerInvariant());

        public NewProjectDialog() : base("New project", "An engagement holds its datasets, steps, tests and parameters", new Size(520, 400))
        {
            int y = 0;
            foreach (var pair in new[] { Tuple.Create("Project name", (Control)_name), Tuple.Create("Client", (Control)_client),
                                         Tuple.Create("Engagement type", (Control)_type), Tuple.Create("Phase", (Control)_phase) })
            {
                Body.Controls.Add(Caption(pair.Item1, y));
                pair.Item2.SetBounds(0, y + 24, 476, 28);
                Body.Controls.Add(pair.Item2);
                y += 66;
            }
            Primary("Create project", () => { if (_name.Text.Trim().Length > 0) Ok(); });
            Cancel();
        }
    }

    /// <summary>Project parameters used as {{name}} in SQL and steps.</summary>
    internal sealed class ParametersDialog : DialogBase
    {
        private readonly DataGridView _grid = new DataGridView { Dock = DockStyle.Fill };
        public Dictionary<string, object> Parameters { get; private set; }

        public ParametersDialog(Dictionary<string, object> current)
            : base("Parameters", "Use them as {{name}} in SQL and operation settings. Changing one re-runs every step that uses it.", new Size(560, 440), true)
        {
            Ui.StyleGrid(_grid, readOnly: false);
            _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            _grid.Columns.Add("Name", "Name");
            _grid.Columns.Add("Value", "Value");
            foreach (var kv in current ?? new Dictionary<string, object>())
                _grid.Rows.Add(kv.Key, Convert.ToString(kv.Value, CultureInfo.InvariantCulture));
            Body.Controls.Add(_grid);
            Primary("Save", () =>
            {
                _grid.EndEdit();
                var d = new Dictionary<string, object>();
                foreach (DataGridViewRow r in _grid.Rows)
                {
                    if (r.IsNewRow) continue;
                    var k = Convert.ToString(r.Cells[0].Value ?? "").Trim();
                    var v = Convert.ToString(r.Cells[1].Value ?? "").Trim();
                    if (k.Length == 0) continue;
                    if (!System.Text.RegularExpressions.Regex.IsMatch(k, "^[A-Za-z_][A-Za-z0-9_]*$"))
                    { MessageBox.Show(this, $"'{k}' isn't a valid name: use letters, digits and underscores.", Text); return; }
                    double num;
                    if (double.TryParse(v.Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out num)) d[k] = num; else d[k] = v;
                }
                Parameters = d;
                Ok();
            });
            Cancel();
        }
    }

    /// <summary>Search every operation (like the desktop app's Ctrl K palette).</summary>
    internal sealed class OperationPicker : DialogBase
    {
        private readonly TextBox _search = Ui.TextBox("", "Search operations");
        private readonly ListView _list = new ListView { View = View.Details, FullRowSelect = true, HeaderStyle = ColumnHeaderStyle.None, BorderStyle = BorderStyle.None, Font = Ui.Body, HideSelection = false };
        public string OperationId { get; private set; }

        public OperationPicker(string filterCategory = null)
            : base(filterCategory == null ? "Find an operation" : "Operations", "Type to filter; Enter opens it", new Size(640, 560), true)
        {
            _search.Dock = DockStyle.Top;
            _search.Font = Ui.Heading;
            _list.Dock = DockStyle.Fill;
            _list.Columns.Add("Operation", 330);
            _list.Columns.Add("Category", 220);
            _list.ShowGroups = true;
            var spacer = new Panel { Dock = DockStyle.Top, Height = 8 };
            Body.Controls.Add(_list);
            Body.Controls.Add(spacer);
            Body.Controls.Add(_search);
            Fill("", filterCategory);
            _search.TextChanged += (s, e) => Fill(_search.Text, filterCategory);
            _search.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Down && _list.Items.Count > 0) { _list.Focus(); _list.Items[0].Selected = true; e.Handled = true; }
                if (e.KeyCode == Keys.Enter) { Pick(); e.SuppressKeyPress = true; }
            };
            _list.DoubleClick += (s, e) => Pick();
            _list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) Pick(); };
            Primary("Open", Pick);
            Cancel();
            Shown += (s, e) => _search.Focus();
        }

        private void Fill(string q, string category)
        {
            q = (q ?? "").Trim().ToLowerInvariant();
            _list.BeginUpdate();
            _list.Items.Clear();
            _list.Groups.Clear();
            var groups = new Dictionary<string, ListViewGroup>();
            foreach (var op in AddIn.Operations ?? new List<Dictionary<string, object>>())
            {
                if (category != null && Json.Str(op, "category") != category) continue;
                var name = Json.Str(op, "display_name");
                var cat = Json.Str(op, "category_label", Json.Str(op, "category"));
                if (q.Length > 0 && !(name.ToLowerInvariant().Contains(q) || cat.ToLowerInvariant().Contains(q) ||
                                      (q.Length > 2 && Json.Str(op, "description").ToLowerInvariant().Contains(q)))) continue;
                ListViewGroup g;
                if (!groups.TryGetValue(cat, out g)) { g = new ListViewGroup(cat, cat); groups[cat] = g; _list.Groups.Add(g); }
                var kind = Json.Str(op, "kind");
                var it = new ListViewItem(new[] { name, kind == "dataset" ? "creates a dataset" : kind == "wizard" ? "guided" : kind == "ai" ? "uses AI" : "" }, g)
                { Tag = Json.Str(op, "id"), ToolTipText = Json.Str(op, "description") };
                _list.Items.Add(it);
            }
            _list.ShowItemToolTips = true;
            _list.EndUpdate();
            if (_list.Items.Count > 0) _list.Items[0].Selected = true;
        }

        private void Pick()
        {
            var it = _list.SelectedItems.Count > 0 ? _list.SelectedItems[0] : (_list.Items.Count > 0 ? _list.Items[0] : null);
            if (it == null) return;
            OperationId = it.Tag as string;
            Ok();
        }
    }

    /// <summary>Choose and configure the AI provider (keys stay on this computer).</summary>
    internal sealed class AiProvidersDialog : DialogBase
    {
        private readonly ListBox _list = new ListBox { Font = Ui.Body, BorderStyle = BorderStyle.None, IntegralHeight = false, DrawMode = DrawMode.OwnerDrawFixed, ItemHeight = 40 };
        private readonly TextBox _key = Ui.TextBox("", "Paste your API key");
        private readonly ComboBox _model = Ui.Combo(new string[0], null, editable: true);
        private readonly TextBox _url = Ui.TextBox();
        private readonly CheckBox _default = new CheckBox { Text = "Use for the assistant", AutoSize = true, Checked = true };
        private readonly Label _about = Ui.Label("", Ui.Small, Ui.Text2, wrap: true, maxWidth: 380);
        private List<Dictionary<string, object>> _providers = new List<Dictionary<string, object>>();

        public AiProvidersDialog() : base("AI providers", "Keys are stored on this computer (Windows Credential Manager when available)", new Size(760, 480))
        {
            _list.SetBounds(0, 0, 230, 340);
            _key.UseSystemPasswordChar = true;
            var right = new Panel { Bounds = new Rectangle(250, 0, 470, 340), BackColor = Ui.Surface };
            _about.Location = new Point(0, 0);
            right.Controls.Add(_about);
            int y = 56;
            foreach (var pair in new[] { Tuple.Create("API key", (Control)_key), Tuple.Create("Model", (Control)_model), Tuple.Create("Server address", (Control)_url) })
            {
                var c = Caption(pair.Item1, y); right.Controls.Add(c);
                pair.Item2.SetBounds(0, y + 24, 440, 28); right.Controls.Add(pair.Item2);
                y += 64;
            }
            _default.Location = new Point(0, y + 4);
            right.Controls.Add(_default);
            Body.Controls.Add(_list);
            Body.Controls.Add(right);
            _list.DrawItem += DrawProvider;
            _list.SelectedIndexChanged += (s, e) => LoadSelected();
            Primary("Save provider", Save);
            var remove = Foot.Add(new FlatButton("Remove", ButtonKind.Ghost));
            remove.Click += (s, e) =>
            {
                var p = Selected; if (p == null) return;
                Commands.Fire("ai_remove_provider", "key", Json.Str(p, "key"));
                Task.Delay(300).ContinueWith(_ => BeginInvoke((Action)Reload));
            };
            Cancel("Close");
            Shown += (s, e) => Reload();
        }

        private Dictionary<string, object> Selected => _list.SelectedIndex >= 0 && _list.SelectedIndex < _providers.Count ? _providers[_list.SelectedIndex] : null;

        private void Reload()
        {
            Task.Run(async () =>
            {
                try
                {
                    var r = await AddIn.Engine.CallAsync("ai_providers").ConfigureAwait(false);
                    BeginInvoke((Action)(() =>
                    {
                        _providers = Json.Objects(r).ToList();
                        _list.Items.Clear();
                        foreach (var p in _providers) _list.Items.Add(Json.Str(p, "label"));
                        var ix = _providers.FindIndex(p => Json.Bool(p, "is_default"));
                        _list.SelectedIndex = ix >= 0 ? ix : (_providers.Count > 0 ? 0 : -1);
                    }));
                }
                catch (Exception ex) { BeginInvoke((Action)(() => MessageBox.Show(this, ex.InnerException?.Message ?? ex.Message, Text))); }
            });
        }

        private void DrawProvider(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= _providers.Count) return;
            var p = _providers[e.Index];
            bool sel = (e.State & DrawItemState.Selected) != 0;
            using (var b = new SolidBrush(sel ? Ui.AccentSoft : Ui.Surface)) e.Graphics.FillRectangle(b, e.Bounds);
            TextRenderer.DrawText(e.Graphics, Json.Str(p, "label"), sel ? Ui.Strong : Ui.Body, new Point(e.Bounds.X + 8, e.Bounds.Y + 4), sel ? Ui.AccentText : Ui.Text);
            TextRenderer.DrawText(e.Graphics, Json.Bool(p, "local") ? "Runs on this computer" : "Cloud · your API key", Ui.Small, new Point(e.Bounds.X + 8, e.Bounds.Y + 22), Ui.Muted);
            if (Json.Bool(p, "configured"))
                TextRenderer.DrawText(e.Graphics, Json.Bool(p, "is_default") ? "Default" : "Ready", Ui.Small, new Rectangle(e.Bounds.Right - 70, e.Bounds.Y + 12, 62, 16), Ui.Success, TextFormatFlags.Right);
        }

        private void LoadSelected()
        {
            var p = Selected;
            if (p == null) return;
            _key.Text = "";
            _key.Enabled = Json.Bool(p, "needs_key");
            Cue.Set(_key, Json.Bool(p, "has_key") ? "Saved · leave blank to keep it" : "Paste your API key");
            _model.Items.Clear();
            foreach (var m in Json.Arr(Json.Get(p, "models"))) _model.Items.Add(Convert.ToString(m));
            _model.Text = Json.Str(p, "model");
            _url.Text = Json.Str(p, "base_url");
            _default.Checked = Json.Bool(p, "is_default") || !_providers.Any(x => Json.Bool(x, "configured"));
            _about.Text = Json.Bool(p, "local")
                ? "Runs a model on your own machine (start the server first, e.g. 'ollama serve'). No data leaves this computer."
                : "Dataset summaries and query results you ask about are sent to this provider. Prompts and answers are logged locally.";
        }

        private void Save()
        {
            var p = Selected;
            if (p == null) return;
            if (Json.Bool(p, "needs_key") && !Json.Bool(p, "has_key") && _key.Text.Trim().Length == 0)
            { MessageBox.Show(this, "Paste the API key first.", Text); return; }
            var args = Commands.P("key", Json.Str(p, "key"), "api_key", _key.Text.Trim(), "model", _model.Text.Trim(),
                                  "base_url", _url.Text.Trim(), "make_default", _default.Checked);
            Task.Run(async () =>
            {
                try
                {
                    await AddIn.Engine.CallAsync("ai_save_provider", args).ConfigureAwait(false);
                    BeginInvoke((Action)(() => { Reload(); MessageBox.Show(this, "Saved.", Text); }));
                }
                catch (Exception ex) { BeginInvoke((Action)(() => MessageBox.Show(this, ex.InnerException?.Message ?? ex.Message, Text))); }
            });
        }
    }

    /// <summary>Chart builder: the engine's 14 chart types, previewed live, inserted as a picture.</summary>
    internal sealed class ChartDialog : DialogBase
    {
        private readonly string _datasetId;
        private readonly List<Dictionary<string, object>> _types;
        private readonly List<string> _columns;
        private readonly HashSet<string> _numeric;
        private readonly ListBox _typeList = new ListBox { Font = Ui.Body, BorderStyle = BorderStyle.FixedSingle, IntegralHeight = false };
        private readonly FlowLayoutPanel _params = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true, BackColor = Ui.Surface };
        private readonly TextBox _title = Ui.TextBox("", "Chart title (optional)");
        private readonly PictureBox _pic = new PictureBox { SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle };
        private readonly Label _err = Ui.Label("", Ui.Body, Ui.Danger, wrap: true, maxWidth: 520);
        private readonly Dictionary<string, Func<object>> _readers = new Dictionary<string, Func<object>>();
        private readonly Timer _timer = new Timer { Interval = 400 };
        private string _path;
        private int _seq;

        public ChartDialog(string datasetId, string datasetName, List<Dictionary<string, object>> types, IEnumerable<Dictionary<string, object>> columns)
            : base("Chart", datasetName, new Size(1060, 640), true)
        {
            _datasetId = datasetId;
            _types = types;
            var cols = columns.ToList();
            _columns = cols.Select(c => Json.Str(c, "name")).ToList();
            _numeric = new HashSet<string>(cols.Where(c => { var t = Json.Str(c, "dtype"); return t.StartsWith("Float") || t.StartsWith("Int") || t.StartsWith("UInt") || t.StartsWith("Decimal"); }).Select(c => Json.Str(c, "name")));

            var left = new Panel { Dock = DockStyle.Left, Width = 330, BackColor = Ui.Surface, Padding = new Padding(0, 0, 16, 0) };
            _typeList.Dock = DockStyle.Top; _typeList.Height = 220;
            foreach (var t in types) _typeList.Items.Add(Json.Str(t, "label"));
            _title.Dock = DockStyle.Top;
            _params.Dock = DockStyle.Fill;
            left.Controls.Add(_params);
            left.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 8 });
            left.Controls.Add(_title);
            left.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 10 });
            left.Controls.Add(_typeList);
            _pic.Dock = DockStyle.Fill;
            _err.Dock = DockStyle.Top;
            Body.Controls.Add(_pic);
            Body.Controls.Add(_err);
            Body.Controls.Add(left);
            _typeList.SelectedIndexChanged += (s, e) => BuildParams();
            _title.TextChanged += (s, e) => Changed();
            _pic.Resize += (s, e) => Changed();
            _timer.Tick += (s, e) => { _timer.Stop(); Render(); };
            Primary("Insert into sheet", () => Finish(false));
            var pin = Foot.Add(new FlatButton("Insert and add to report", ButtonKind.Soft));
            pin.Click += (s, e) => Finish(true);
            Cancel();
            _typeList.SelectedIndex = Math.Max(0, types.FindIndex(t => Json.Str(t, "key") == "bar"));
            FormClosed += (s, e) => _timer.Dispose();
        }

        public string ImagePath => _path;
        public bool Pin { get; private set; }
        public string ChartType => Json.Str(_types[_typeList.SelectedIndex], "key");
        public string ChartTitle => _title.Text.Trim();
        public Dictionary<string, object> Params => _readers.ToDictionary(kv => kv.Key, kv => kv.Value()).Where(kv => kv.Value != null).ToDictionary(kv => kv.Key, kv => kv.Value);

        private void Changed() { _timer.Stop(); _timer.Start(); }

        private void BuildParams()
        {
            _params.Controls.Clear();
            _readers.Clear();
            var t = _types[_typeList.SelectedIndex];
            var used = new HashSet<string>();
            foreach (var p in Json.Objects(Json.Get(t, "params")))
            {
                var key = Json.Str(p, "key");
                bool req = Json.Bool(p, "required"), numeric = Json.Bool(p, "numeric");
                _params.Controls.Add(new Label { Text = Json.Str(p, "label") + (req ? "" : "  optional"), Font = Ui.Strong, AutoSize = true, Margin = new Padding(0, 8, 0, 3) });
                string guess = !req ? null : numeric ? _columns.FirstOrDefault(c => _numeric.Contains(c) && !used.Contains(c))
                                                    : _columns.FirstOrDefault(c => !_numeric.Contains(c) && !used.Contains(c)) ?? _columns.FirstOrDefault(c => !used.Contains(c));
                if (guess != null) used.Add(guess);
                if (Json.Bool(p, "multi"))
                {
                    var list = new CheckedListBox { Width = 300, Height = 110, CheckOnClick = true, BorderStyle = BorderStyle.FixedSingle };
                    foreach (var c in _columns) list.Items.Add(c, c == guess);
                    list.ItemCheck += (s, e) => BeginInvoke((Action)Changed);
                    _readers[key] = () => { var v = list.CheckedItems.Cast<object>().Select(o => (object)o.ToString()).ToList(); return v.Count == 0 ? null : v; };
                    _params.Controls.Add(list);
                }
                else
                {
                    var items = new List<string>(); if (!req) items.Add("(none)"); items.AddRange(_columns);
                    var cb = Ui.Combo(items, guess ?? "(none)"); cb.Width = 300;
                    cb.SelectedIndexChanged += (s, e) => Changed();
                    _readers[key] = () => { var v = cb.SelectedItem as string; return v == null || v == "(none)" ? null : v; };
                    _params.Controls.Add(cb);
                }
            }
            Changed();
        }

        private void Render()
        {
            var seq = ++_seq;
            var args = Commands.P("dataset_id", _datasetId, "chart_type", ChartType, "params", Params, "title", ChartTitle,
                                  "width_px", Math.Max(400, _pic.Width), "height_px", Math.Max(300, _pic.Height));
            Task.Run(async () =>
            {
                string path = null, err = null;
                try { path = Json.Str(await AddIn.Engine.CallObjectAsync("chart", args).ConfigureAwait(false), "path"); }
                catch (Exception ex) { err = ex.InnerException?.Message ?? ex.Message; }
                if (IsDisposed) return;
                try
                {
                    BeginInvoke((Action)(() =>
                    {
                        if (seq != _seq) return;
                        _err.Text = err ?? "";
                        if (path != null)
                        {
                            _path = path;
                            try { using (var img = Image.FromFile(path)) { var old = _pic.Image; _pic.Image = new Bitmap(img); old?.Dispose(); } } catch { }
                        }
                    }));
                }
                catch { }
            });
        }

        private void Finish(bool pin)
        {
            if (string.IsNullOrEmpty(_path) || _err.Text.Length > 0) return;
            Pin = pin;
            Ok();
        }
    }

    /// <summary>Engagement report export (web page or Excel workbook).</summary>
    internal sealed class ReportExportDialog : DialogBase
    {
        private readonly TextBox _title = Ui.TextBox();
        private readonly TextBox _author = Ui.TextBox("", "Your name");
        private readonly CheckedListBox _sections = new CheckedListBox { CheckOnClick = true, BorderStyle = BorderStyle.None, Font = Ui.Body };
        private static string _lastAuthor = "";
        private static readonly string[][] Sections =
        {
            new[] { "overview", "Engagement overview and parameters" }, new[] { "datasets", "Datasets and sources" },
            new[] { "trail", "Audit trail (every step)" }, new[] { "tests", "Test results with their reports" },
            new[] { "findings", "Findings" }, new[] { "charts", "Charts added to the report" },
        };
        public string ReportTitle => _title.Text.Trim();
        public string Author => _author.Text.Trim();
        public List<object> Included => _sections.CheckedIndices.Cast<int>().Select(i => (object)Sections[i][0]).ToList();
        public string Format { get; private set; }

        public ReportExportDialog(string projectName)
            : base("Engagement report", "Built from the project: every dataset, step, test and finding", new Size(520, 470))
        {
            _title.Text = projectName + " · data analytics report";
            _author.Text = _lastAuthor;
            Body.Controls.Add(Caption("Title", 0)); _title.SetBounds(0, 24, 476, 28); Body.Controls.Add(_title);
            Body.Controls.Add(Caption("Prepared by", 64)); _author.SetBounds(0, 88, 476, 28); Body.Controls.Add(_author);
            Body.Controls.Add(Caption("Sections", 128));
            _sections.SetBounds(0, 152, 476, 150);
            foreach (var s in Sections) _sections.Items.Add(s[1], true);
            Body.Controls.Add(_sections);
            Primary("Web page (.html)", () => Done("html"));
            var xls = Foot.Add(new FlatButton("Excel workbook (.xlsx)"));
            xls.Click += (s, e) => Done("xlsx");
            Cancel();
        }

        private void Done(string format) { Format = format; _lastAuthor = Author; Ok(); }
    }

    /// <summary>Every flag raised by a test, with actions.</summary>
    internal sealed class FindingsDialog : DialogBase
    {
        private readonly DataGridView _grid = new DataGridView { Dock = DockStyle.Fill };
        private readonly List<Dictionary<string, object>> _items;
        public Dictionary<string, object> Selected { get; private set; }
        public string Choice { get; private set; }

        public FindingsDialog(List<Dictionary<string, object>> findings)
            : base("Findings", findings.Count == 0 ? "Nothing flagged yet. Tests that mark rows show their flags here." :
                   $"{findings.Count} flag{(findings.Count == 1 ? "" : "s")} across the project's datasets", new Size(760, 480), true)
        {
            _items = findings;
            Ui.StyleGrid(_grid);
            _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            _grid.Columns.Add("flag", "Flag"); _grid.Columns.Add("dataset", "Dataset");
            _grid.Columns.Add("count", "Flagged rows"); _grid.Columns.Add("share", "Share"); _grid.Columns.Add("step", "From step");
            _grid.Columns["count"].DefaultCellStyle.Alignment = _grid.Columns["share"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            foreach (var f in findings)
                _grid.Rows.Add(Json.Str(f, "column").Replace("_", " "), Json.Str(f, "dataset"), $"{Json.Int(f, "count"):N0} of {Json.Int(f, "total"):N0}",
                               (Json.Num(Json.Get(f, "share")) * 100).ToString("0.0") + "%", Json.Int(f, "step") > 0 ? Json.Int(f, "step").ToString() : "");
            Body.Controls.Add(_grid);
            Primary("Show flagged rows", () => Choose("rows"));
            var report = Foot.Add(new FlatButton("Open report"));
            report.Click += (s, e) => Choose("report");
            var sheet = Foot.Add(new FlatButton("Summary to sheet"));
            sheet.Click += (s, e) => { Choice = "sheet"; Ok(); };
            Cancel("Close");
            _grid.CellDoubleClick += (s, e) => Choose("rows");
        }

        private void Choose(string action)
        {
            if (_grid.SelectedRows.Count == 0) return;
            Selected = _items[_grid.SelectedRows[0].Index];
            if (action == "report" && !Json.Bool(Selected, "hasReport")) { MessageBox.Show(this, "The test that raised this flag has no report.", Text); return; }
            Choice = action;
            Ok();
        }
    }
}
