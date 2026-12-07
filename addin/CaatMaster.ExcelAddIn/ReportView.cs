using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Shows an engine analysis report (services/report_data.py):
    /// verdict, summary figures, the actual-vs-expected chart, tables and notes.</summary>
    internal sealed class ReportView : Panel
    {
        private readonly FlowLayoutPanel _flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true,
            Padding = new Padding(2, 4, 12, 12), BackColor = Ui.Surface,
        };

        public ReportView()
        {
            BackColor = Ui.Surface;
            Controls.Add(_flow);
            _flow.Resize += (s, e) => FitWidths();
        }

        public static string Tone(string verdict)
        {
            var v = (verdict ?? "").ToLowerInvariant();
            if (v.Length == 0) return "accent";
            if (v.Contains("marginal")) return "warning";
            if (v.Contains("non") || v.Contains("investigate")) return "danger";
            return "success";
        }

        public void Display(Dictionary<string, object> report)
        {
            _flow.SuspendLayout();
            _flow.Controls.Clear();
            if (report == null) { _flow.ResumeLayout(); return; }

            var verdict = Json.Str(report, "verdict");
            if (verdict.Length > 0)
            {
                var tone = Tone(verdict);
                var b = new Banner(verdict,
                    tone == "success" ? Ui.SuccessSoft : tone == "warning" ? Ui.WarningSoft : Ui.DangerSoft,
                    tone == "success" ? Ui.Success : tone == "warning" ? Ui.Warning : Ui.Danger)
                { Dock = DockStyle.None, Font = Ui.Heading, Height = 40, Margin = new Padding(0, 0, 0, 12) };
                _flow.Controls.Add(b);
            }

            var kpis = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Margin = new Padding(0, 0, 0, 10), BackColor = Ui.Surface };
            foreach (var s in Json.Objects(Json.Get(report, "summary")))
            {
                var k = Json.Str(s, "k");
                if (k.ToLowerInvariant().Contains("verdict")) continue;
                var cell = new Panel { Width = 170, Height = 50, Margin = new Padding(0, 0, 10, 8), BackColor = Ui.Surface };
                cell.Controls.Add(new Label { Text = k, Font = Ui.Small, ForeColor = Ui.Muted, AutoEllipsis = true, Location = new Point(0, 0), Size = new Size(168, 18) });
                cell.Controls.Add(new Label { Text = Json.Str(s, "v"), Font = Ui.Heading, ForeColor = Ui.Text, AutoEllipsis = true, Location = new Point(0, 18), Size = new Size(168, 26) });
                kpis.Controls.Add(cell);
            }
            _flow.Controls.Add(kpis);

            var chart = Json.Obj(Json.Get(report, "chart"));
            if (chart != null) _flow.Controls.Add(new BarCompare(chart) { Height = 240, Margin = new Padding(0, 0, 0, 14) });

            foreach (var t in Json.Objects(Json.Get(report, "tables")))
            {
                var rows = Json.Arr(Json.Get(t, "rows"));
                var cols = Json.Arr(Json.Get(t, "columns")).Select(c => Convert.ToString(c)).ToList();
                var total = Json.Int(t, "total");
                _flow.Controls.Add(Ui.Label(Json.Str(t, "name") + (total > rows.Length ? $"   (first {rows.Length} of {total:N0})" : ""), Ui.Strong));
                var g = new DataGridView { Height = Math.Min(320, 34 + 26 * Math.Max(1, rows.Length)), Margin = new Padding(0, 4, 0, 14) };
                Ui.StyleGrid(g);
                foreach (var c in cols) g.Columns.Add(c, c.Replace("_", " "));
                foreach (var r in rows) g.Rows.Add(Json.Arr(r).Select(x => (object)Convert.ToString(x)).ToArray());
                g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                _flow.Controls.Add(g);
            }
            foreach (var n in Json.Arr(Json.Get(report, "notes")))
                _flow.Controls.Add(Ui.Label(Convert.ToString(n), Ui.Small, Ui.Muted, wrap: true, maxWidth: 640));
            _flow.ResumeLayout();
            FitWidths();
        }

        private void FitWidths()
        {
            var w = Math.Max(200, _flow.ClientSize.Width - _flow.Padding.Horizontal - 4);
            foreach (Control c in _flow.Controls)
            {
                if (c is DataGridView || c is BarCompare || c is Banner) c.Width = w;
                if (c is FlowLayoutPanel f) f.MaximumSize = new Size(w, 0);
                if (c is Label l && l.MaximumSize.Width > 0) l.MaximumSize = new Size(w, 0);
            }
        }
    }

    /// <summary>Actual-vs-expected bars (Benford digits) drawn with GDI+.</summary>
    internal sealed class BarCompare : Control
    {
        private readonly string[] _labels;
        private readonly double[] _actual, _expected;
        private readonly string _unit, _actualLabel, _expectedLabel;

        public BarCompare(Dictionary<string, object> chart)
        {
            _labels = Json.Arr(Json.Get(chart, "labels")).Select(x => Convert.ToString(x)).ToArray();
            _actual = Json.Arr(Json.Get(chart, "actual")).Select(Json.Num).ToArray();
            _expected = Json.Arr(Json.Get(chart, "expected")).Select(Json.Num).ToArray();
            _unit = Json.Str(chart, "unit");
            _actualLabel = Json.Str(chart, "actualLabel", "Actual");
            _expectedLabel = Json.Str(chart, "expectedLabel", "Expected");
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            Font = Ui.Small;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Ui.Surface);
            if (_labels.Length == 0) return;
            double max = Math.Max(_actual.DefaultIfEmpty(0).Max(), _expected.DefaultIfEmpty(0).Max()) * 1.12;
            if (max <= 0) max = 1;
            var plot = new Rectangle(42, 26, Width - 52, Height - 52);
            // legend
            using (var b = new SolidBrush(Ui.Accent)) g.FillRectangle(b, Width - 230, 6, 10, 10);
            TextRenderer.DrawText(g, _actualLabel, Font, new Point(Width - 216, 3), Ui.Text2);
            using (var p = new Pen(Ui.Warning, 2)) g.DrawLine(p, Width - 140, 11, Width - 126, 11);
            TextRenderer.DrawText(g, _expectedLabel, Font, new Point(Width - 120, 3), Ui.Text2);
            // grid
            using (var grid = new Pen(Color.FromArgb(0xEE, 0xF0, 0xF4)))
                for (int i = 0; i <= 4; i++)
                {
                    int y = plot.Bottom - plot.Height * i / 4;
                    g.DrawLine(grid, plot.Left, y, plot.Right, y);
                    TextRenderer.DrawText(g, (max * i / 4).ToString("0") + _unit, Font, new Rectangle(0, y - 8, 38, 16), Ui.Muted, TextFormatFlags.Right);
                }
            float step = plot.Width / (float)_labels.Length;
            var pts = new List<PointF>();
            for (int i = 0; i < _labels.Length; i++)
            {
                double a = i < _actual.Length ? _actual[i] : 0, x = i < _expected.Length ? _expected[i] : 0;
                float bw = Math.Max(6, step * 0.55f);
                float h = (float)(plot.Height * a / max);
                float cx = plot.Left + step * i + step / 2;
                bool off = Math.Abs(a - x) > Math.Max(1.5, x * 0.25);
                using (var b = new SolidBrush(off ? Ui.Danger : Ui.Accent))
                using (var path = Ui.Round(Rectangle.Round(new RectangleF(cx - bw / 2, plot.Bottom - h, bw, Math.Max(1, h))), 3))
                    g.FillPath(b, path);
                pts.Add(new PointF(cx, (float)(plot.Bottom - plot.Height * x / max)));
                TextRenderer.DrawText(g, _labels[i], Font, new Rectangle((int)(cx - step / 2), plot.Bottom + 4, (int)step, 16), Ui.Text2, TextFormatFlags.HorizontalCenter);
            }
            if (pts.Count > 1) using (var p = new Pen(Ui.Warning, 2)) g.DrawLines(p, pts.ToArray());
            foreach (var pt in pts) using (var b = new SolidBrush(Ui.Warning)) g.FillEllipse(b, pt.X - 3, pt.Y - 3, 6, 6);
        }
    }

    /// <summary>Report dialog for an applied step (or any report dictionary).</summary>
    internal sealed class ReportForm : Form
    {
        public ReportForm(Dictionary<string, object> report, Action toSheet)
        {
            Ui.StyleForm(this, Json.Str(report, "title"), new Size(860, 640));
            var head = new Panel { Dock = DockStyle.Top, Height = 64, Padding = new Padding(20, 14, 20, 0) };
            head.Controls.Add(Ui.Label(Json.Str(report, "title"), Ui.Title));
            var sub = Ui.Label($"{Json.Str(report, "dataset")}  ·  step {Json.Int(report, "step")}", Ui.Small, Ui.Muted);
            sub.Location = new Point(22, 42);
            head.Controls.Add(sub);
            var view = new ReportView { Dock = DockStyle.Fill, Padding = new Padding(20, 6, 8, 0) };
            var footer = new Footer();
            var close = footer.Add(new FlatButton("Close", ButtonKind.Primary));
            close.Click += (s, e) => Close();
            if (toSheet != null)
            {
                var sheet = footer.Add(new FlatButton("Write to sheet"));
                sheet.Click += (s, e) => { toSheet(); Close(); };
            }
            Controls.Add(view);
            Controls.Add(head);
            Controls.Add(footer);
            CancelButton = close;
            view.Display(report);
        }
    }
}
