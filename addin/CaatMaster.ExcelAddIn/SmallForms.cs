using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    internal static class FormStyle
    {
        public static readonly Color Accent = Ui.Accent;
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
                Text = "Tables: " + string.Join(", ", tableNames) + Environment.NewLine + "Parameters: {{name}}    ·    Ctrl+Enter runs    ·    the result becomes a dataset with its own sheet",
                MaximumSize = new Size(640, 0),
                AutoSize = true, ForeColor = FormStyle.Muted, Margin = new Padding(0, 0, 0, 8),
            });
            layout.Controls.Add(_query);
            var run = FormStyle.Primary("Run as a new dataset");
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
