using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// One dialog for every operation, generated from the registry's
    /// parameter_schema. Supported types: column, list[column], string, text,
    /// int, float/number, bool, list[str|string|int|float], and dict/list[dict]
    /// (entered as JSON). Options become drop-downs.
    /// </summary>
    internal sealed class OperationForm : Form
    {
        private readonly Dictionary<string, object> _schema;
        private readonly Dictionary<string, Func<object>> _readers = new Dictionary<string, Func<object>>();
        public Dictionary<string, object> Parameters { get; } = new Dictionary<string, object>();

        public OperationForm(Dictionary<string, object> operation, IList<string> columns, string datasetName)
        {
            _schema = Json.Obj(Json.Get(operation, "parameter_schema")) ?? new Dictionary<string, object>();
            Text = Json.Str(operation, "display_name");
            Font = new Font("Segoe UI", 9.5f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(16);
            BackColor = Color.White;

            var root = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, Dock = DockStyle.Fill };
            root.Controls.Add(new Label
            {
                Text = Json.Str(operation, "display_name"),
                Font = new Font("Segoe UI Semibold", 13f),
                AutoSize = true,
                Margin = new Padding(0, 0, 0, 2),
            });
            root.Controls.Add(new Label
            {
                Text = Json.Str(operation, "description") + Environment.NewLine + "Dataset: " + datasetName,
                ForeColor = Color.FromArgb(0x59, 0x61, 0x6E),
                AutoSize = true,
                MaximumSize = new Size(460, 0),
                Margin = new Padding(0, 0, 0, 12),
            });

            var grid = new TableLayoutPanel { ColumnCount = 2, AutoSize = true };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 170));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 300));
            foreach (var kv in _schema)
            {
                var spec = Json.Obj(kv.Value) ?? new Dictionary<string, object>();
                var label = Json.Str(spec, "label", kv.Key) + (Json.Bool(spec, "required") ? " *" : "");
                grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 8, 8, 4) });
                grid.Controls.Add(BuildEditor(kv.Key, spec, columns));
            }
            root.Controls.Add(grid);

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 14, 0, 0) };
            var ok = new Button { Text = "Apply", DialogResult = DialogResult.None, AutoSize = true, BackColor = Color.FromArgb(0x5B, 0x5B, 0xD6), ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Padding = new Padding(10, 3, 10, 3) };
            ok.FlatAppearance.BorderSize = 0;
            ok.Click += (s, e) => { if (Collect()) { DialogResult = DialogResult.OK; Close(); } };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true, FlatStyle = FlatStyle.System };
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            root.Controls.Add(buttons);

            Controls.Add(root);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private Control BuildEditor(string key, Dictionary<string, object> spec, IList<string> columns)
        {
            var type = Json.Str(spec, "type", "string");
            var def = Json.Get(spec, "default");
            var options = Json.Arr(Json.Get(spec, "options")).Select(o => Convert.ToString(o, CultureInfo.InvariantCulture)).ToList();
            var width = 300;

            if (type == "column")
            {
                var cb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = width };
                if (!Json.Bool(spec, "required")) cb.Items.Add("");
                foreach (var c in columns) cb.Items.Add(c);
                if (cb.Items.Count > 0) cb.SelectedIndex = 0;
                _readers[key] = () => string.IsNullOrEmpty(cb.SelectedItem as string) ? null : cb.SelectedItem;
                return cb;
            }
            if (type == "list[column]")
            {
                var list = new CheckedListBox { Width = width, Height = 120, CheckOnClick = true };
                foreach (var c in columns) list.Items.Add(c);
                _readers[key] = () => list.CheckedItems.Cast<object>().Select(o => o.ToString()).ToList();
                return list;
            }
            if (type == "bool")
            {
                var chk = new CheckBox { Checked = def is bool b && b, AutoSize = true };
                _readers[key] = () => chk.Checked;
                return chk;
            }
            if (type == "int" || type == "float" || type == "number")
            {
                var num = new NumericUpDown
                {
                    Width = 140, Minimum = -1000000000, Maximum = 1000000000,
                    DecimalPlaces = type == "int" ? 0 : 4,
                    Increment = type == "int" ? 1 : 0.1m,
                };
                if (def != null) num.Value = Convert.ToDecimal(def, CultureInfo.InvariantCulture);
                _readers[key] = () => type == "int" ? (object)(int)num.Value : (double)num.Value;
                return num;
            }
            if (options.Count > 0)
            {
                var cb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = width };
                foreach (var o in options) cb.Items.Add(o);
                var d = Convert.ToString(def, CultureInfo.InvariantCulture);
                cb.SelectedIndex = Math.Max(0, options.IndexOf(d));
                _readers[key] = () => cb.SelectedItem;
                return cb;
            }
            if (type.StartsWith("list[") || type == "list")
            {
                var tb = new TextBox { Width = width };
                _readers[key] = () =>
                {
                    var parts = tb.Text.Split(',').Select(p => p.Trim()).Where(p => p.Length > 0).ToList();
                    if (type == "list[int]") return parts.Select(p => int.Parse(p, CultureInfo.InvariantCulture)).ToList();
                    if (type == "list[float]") return parts.Select(p => double.Parse(p, CultureInfo.InvariantCulture)).ToList();
                    if (type == "list[dict]" || type == "list") return tb.Text.Trim().Length == 0 ? null : Json.Parse(tb.Text);
                    return parts;
                };
                SetCue(tb, type == "list[dict]" || type == "list" ? "JSON list" : "comma-separated");
                return tb;
            }
            if (type == "dict")
            {
                var tb = new TextBox { Width = width, Height = 70, Multiline = true, ScrollBars = ScrollBars.Vertical, Font = new Font("Consolas", 9f) };
                if (def != null) tb.Text = Json.Serialize(def);
                _readers[key] = () => tb.Text.Trim().Length == 0 ? null : Json.Parse(tb.Text);
                SetCue(tb, "JSON object");
                return tb;
            }
            var text = new TextBox { Width = width, Multiline = type == "text", Height = type == "text" ? 90 : 24 };
            if (type == "text") text.Font = new Font("Consolas", 9.5f);
            if (def != null) text.Text = Convert.ToString(def, CultureInfo.InvariantCulture);
            SetCue(text, Json.Str(spec, "placeholder"));
            _readers[key] = () => text.Text.Length == 0 ? null : text.Text;
            return text;
        }

        private static void SetCue(TextBox tb, string cue)
        {
            if (!string.IsNullOrEmpty(cue)) new ToolTip().SetToolTip(tb, cue);
        }

        private bool Collect()
        {
            Parameters.Clear();
            foreach (var kv in _schema)
            {
                var spec = Json.Obj(kv.Value) ?? new Dictionary<string, object>();
                object value;
                try { value = _readers[kv.Key](); }
                catch (Exception ex)
                {
                    MessageBox.Show(this, $"{Json.Str(spec, "label", kv.Key)}: {ex.Message}", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                bool empty = value == null || (value is System.Collections.ICollection c && c.Count == 0);
                if (empty && Json.Bool(spec, "required"))
                {
                    MessageBox.Show(this, $"{Json.Str(spec, "label", kv.Key)} is required.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (!empty) Parameters[kv.Key] = value;
            }
            return true;
        }
    }
}
