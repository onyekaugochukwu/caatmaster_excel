using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    internal static class FormStyle
    {
        public static readonly Color Accent = Color.FromArgb(0x5B, 0x5B, 0xD6);
        public static readonly Color Muted = Color.FromArgb(0x59, 0x61, 0x6E);

        public static void Apply(Form f, string title)
        {
            f.Text = title;
            f.Font = new Font("Segoe UI", 9.5f);
            f.FormBorderStyle = FormBorderStyle.FixedDialog;
            f.MaximizeBox = f.MinimizeBox = false;
            f.StartPosition = FormStartPosition.CenterScreen;
            f.BackColor = Color.White;
            f.Padding = new Padding(16);
        }

        public static Button Primary(string text)
        {
            var b = new Button { Text = text, AutoSize = true, BackColor = Accent, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Padding = new Padding(10, 3, 10, 3) };
            b.FlatAppearance.BorderSize = 0;
            return b;
        }
    }

    /// <summary>Benford options: column, digits, minimum amount.</summary>
    internal sealed class BenfordForm : Form
    {
        private readonly ComboBox _column = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 240 };
        private readonly RadioButton _one = new RadioButton { Text = "First digit", Checked = true, AutoSize = true };
        private readonly RadioButton _two = new RadioButton { Text = "First two digits", AutoSize = true };
        private readonly TextBox _min = new TextBox { Text = "10", Width = 100 };
        private readonly CheckBox _rows = new CheckBox { Text = "Also add per-row Benford columns to the dataset", AutoSize = true };

        public string Column => _column.SelectedItem as string;
        public int Digits => _two.Checked ? 2 : 1;
        public double MinValue => double.TryParse(_min.Text, NumberStyles.Any, CultureInfo.CurrentCulture, out var v) ? v : 10;
        public bool AddRowColumns => _rows.Checked;

        public BenfordForm(IEnumerable<string> numericColumns, string datasetName)
        {
            FormStyle.Apply(this, "Benford's Law");
            AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink;
            foreach (var c in numericColumns) _column.Items.Add(c);
            var amount = _column.FindStringExact("Amount");
            _column.SelectedIndex = amount >= 0 ? amount : (_column.Items.Count > 0 ? 0 : -1);

            var t = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Fill };
            t.Controls.Add(new Label { Text = "Dataset", AutoSize = true, ForeColor = FormStyle.Muted, Margin = new Padding(0, 6, 12, 6) });
            t.Controls.Add(new Label { Text = datasetName, AutoSize = true, Margin = new Padding(0, 6, 0, 6) });
            t.Controls.Add(new Label { Text = "Amount column", AutoSize = true, Margin = new Padding(0, 8, 12, 6) });
            t.Controls.Add(_column);
            t.Controls.Add(new Label { Text = "Digits tested", AutoSize = true, Margin = new Padding(0, 8, 12, 6) });
            var radios = new FlowLayoutPanel { AutoSize = true };
            radios.Controls.Add(_one); radios.Controls.Add(_two);
            t.Controls.Add(radios);
            t.Controls.Add(new Label { Text = "Ignore amounts below", AutoSize = true, Margin = new Padding(0, 8, 12, 6) });
            t.Controls.Add(_min);
            t.Controls.Add(new Label());
            t.Controls.Add(_rows);

            var run = FormStyle.Primary("Run test");
            run.Click += (s, e) =>
            {
                if (Column == null) { MessageBox.Show(this, "This dataset has no numeric column.", Text); return; }
                DialogResult = DialogResult.OK; Close();
            };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 12, 0, 0) };
            buttons.Controls.Add(run); buttons.Controls.Add(cancel);
            t.SetColumnSpan(buttons, 2);
            t.Controls.Add(buttons);
            Controls.Add(t);
            AcceptButton = run; CancelButton = cancel;
        }
    }

    /// <summary>DuckDB SQL over every loaded dataset.</summary>
    internal sealed class SqlForm : Form
    {
        private readonly TextBox _query = new TextBox
        {
            Multiline = true, AcceptsReturn = true, AcceptsTab = true, ScrollBars = ScrollBars.Both, WordWrap = false,
            Font = new Font("Consolas", 10.5f), Width = 640, Height = 260,
        };
        public string Query => _query.Text;

        public SqlForm(IList<string> tableNames, string lastQuery)
        {
            FormStyle.Apply(this, "SQL (DuckDB)");
            AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _query.Text = string.IsNullOrWhiteSpace(lastQuery)
                ? "SELECT *\r\nFROM " + (tableNames.Count > 0 ? tableNames[0] : "my_table") + "\r\nLIMIT 100"
                : lastQuery;
            var layout = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, Dock = DockStyle.Fill };
            layout.Controls.Add(new Label
            {
                Text = "Tables: " + string.Join(", ", tableNames) + "    ·    Parameters: {{name}}    ·    Ctrl+Enter runs",
                AutoSize = true, ForeColor = FormStyle.Muted, Margin = new Padding(0, 0, 0, 8),
            });
            layout.Controls.Add(_query);
            var run = FormStyle.Primary("Run to new sheet");
            run.Click += (s, e) => { DialogResult = DialogResult.OK; Close(); };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 12, 0, 0) };
            buttons.Controls.Add(run); buttons.Controls.Add(cancel);
            layout.Controls.Add(buttons);
            Controls.Add(layout);
            CancelButton = cancel;
            _query.KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; run.PerformClick(); }
            };
        }
    }
}
