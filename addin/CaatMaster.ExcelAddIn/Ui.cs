using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Design tokens and small modern controls shared by every dialog
    /// and task pane (same palette as the CaatMaster desktop app's Fluent light theme).</summary>
    internal static class Ui
    {
        public static readonly Color Accent = Color.FromArgb(0x5B, 0x5F, 0xDE);
        public static readonly Color AccentHover = Color.FromArgb(0x44, 0x47, 0xC7);
        public static readonly Color AccentSoft = Color.FromArgb(0xEE, 0xEF, 0xFC);
        public static readonly Color AccentText = Color.FromArgb(0x3B, 0x3E, 0xB0);
        public static readonly Color Text = Color.FromArgb(0x1D, 0x24, 0x33);
        public static readonly Color Text2 = Color.FromArgb(0x4B, 0x55, 0x63);
        public static readonly Color Muted = Color.FromArgb(0x6B, 0x72, 0x80);
        public static readonly Color Border = Color.FromArgb(0xD9, 0xDD, 0xE5);
        public static readonly Color Surface = Color.White;
        public static readonly Color Surface2 = Color.FromArgb(0xF6, 0xF7, 0xF9);
        public static readonly Color Hover = Color.FromArgb(0xF0, 0xF2, 0xF5);
        public static readonly Color Success = Color.FromArgb(0x2E, 0x7D, 0x32);
        public static readonly Color SuccessSoft = Color.FromArgb(0xE8, 0xF5, 0xE9);
        public static readonly Color Warning = Color.FromArgb(0xB2, 0x6A, 0x00);
        public static readonly Color WarningSoft = Color.FromArgb(0xFF, 0xF4, 0xE0);
        public static readonly Color Danger = Color.FromArgb(0xC6, 0x28, 0x28);
        public static readonly Color DangerSoft = Color.FromArgb(0xFD, 0xEC, 0xEC);

        private static readonly string Family = FontExists("Segoe UI Variable Text") ? "Segoe UI Variable Text" : "Segoe UI";
        public static readonly Font Body = new Font(Family, 9.5f);
        public static readonly Font Small = new Font(Family, 8.5f);
        public static readonly Font Strong = new Font(Family, 9.5f, FontStyle.Bold);
        public static readonly Font Title = new Font(FontExists("Segoe UI Variable Display") ? "Segoe UI Variable Display" : "Segoe UI Semibold", 14f);
        public static readonly Font Heading = new Font(FontExists("Segoe UI Variable Display") ? "Segoe UI Variable Display" : "Segoe UI Semibold", 11f);
        public static readonly Font Mono = new Font(FontExists("Cascadia Mono") ? "Cascadia Mono" : "Consolas", 9.5f);

        private static bool FontExists(string name)
        {
            try { using (var f = new Font(name, 9f)) return string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase); }
            catch { return false; }
        }

        public static void StyleForm(Form f, string title, Size size, bool resizable = true)
        {
            f.Text = title;
            f.Font = Body;
            f.BackColor = Surface;
            f.ForeColor = Text;
            f.StartPosition = FormStartPosition.CenterScreen;
            f.ShowInTaskbar = false;
            f.MinimizeBox = false;
            f.FormBorderStyle = resizable ? FormBorderStyle.Sizable : FormBorderStyle.FixedDialog;
            f.MaximizeBox = resizable;
            f.ClientSize = size;
            if (resizable) f.MinimumSize = new Size(Math.Min(size.Width, 640), Math.Min(size.Height, 420));
        }

        public static Label Label(string text, Font font = null, Color? color = null, bool wrap = false, int maxWidth = 0)
        {
            var l = new Label { Text = text, Font = font ?? Body, ForeColor = color ?? Text, AutoSize = true, BackColor = Color.Transparent };
            if (wrap) l.MaximumSize = new Size(maxWidth > 0 ? maxWidth : 420, 0);
            return l;
        }

        public static TextBox TextBox(string text = "", string cue = "", bool multiline = false, bool mono = false)
        {
            var t = new TextBox
            {
                Text = text ?? "", Font = mono ? Mono : Body, BorderStyle = BorderStyle.FixedSingle, Multiline = multiline,
                ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None, AcceptsReturn = multiline,
            };
            if (!string.IsNullOrEmpty(cue)) Cue.Set(t, cue);
            return t;
        }

        public static ComboBox Combo(IEnumerable<string> items, string selected = null, bool editable = false)
        {
            var c = new ComboBox { DropDownStyle = editable ? ComboBoxStyle.DropDown : ComboBoxStyle.DropDownList, FlatStyle = FlatStyle.Flat, Font = Body };
            foreach (var i in items ?? Enumerable.Empty<string>()) c.Items.Add(i);
            if (selected != null)
            {
                var ix = c.Items.IndexOf(selected);
                if (ix >= 0) c.SelectedIndex = ix; else if (editable) c.Text = selected;
            }
            if (c.SelectedIndex < 0 && !editable && c.Items.Count > 0) c.SelectedIndex = 0;
            return c;
        }

        public static void StyleGrid(DataGridView g, bool readOnly = true)
        {
            g.BackgroundColor = Surface;
            g.BorderStyle = BorderStyle.None;
            g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            g.GridColor = Color.FromArgb(0xEE, 0xF0, 0xF4);
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            g.ColumnHeadersDefaultCellStyle.BackColor = Surface2;
            g.ColumnHeadersDefaultCellStyle.ForeColor = Text2;
            g.ColumnHeadersDefaultCellStyle.Font = new Font(Body, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Padding = new Padding(6, 4, 6, 4);
            g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Surface2;
            g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            g.ColumnHeadersHeight = 32;
            g.DefaultCellStyle.Font = Body;
            g.DefaultCellStyle.ForeColor = Text;
            g.DefaultCellStyle.SelectionBackColor = AccentSoft;
            g.DefaultCellStyle.SelectionForeColor = Text;
            g.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
            g.RowTemplate.Height = 26;
            g.RowHeadersVisible = false;
            g.AllowUserToResizeRows = false;
            g.ReadOnly = readOnly;
            g.AllowUserToAddRows = !readOnly;
            g.AllowUserToDeleteRows = !readOnly;
            g.SelectionMode = readOnly ? DataGridViewSelectionMode.FullRowSelect : DataGridViewSelectionMode.CellSelect;
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
        }

        public static string Fmt(object v)
        {
            if (v == null) return "";
            if (v is decimal || v is double || v is float || v is int || v is long)
            {
                var d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                if (Math.Abs(d - Math.Round(d)) < 1e-9 && Math.Abs(d) < 1e15) return d.ToString("#,##0", CultureInfo.CurrentCulture);
                return d.ToString("#,##0.00", CultureInfo.CurrentCulture);
            }
            return Convert.ToString(v, CultureInfo.CurrentCulture);
        }

        public static GraphicsPath Round(Rectangle r, int radius)
        {
            var p = new GraphicsPath();
            int d = radius * 2;
            if (d <= 0) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }

    /// <summary>Grey hint text inside an empty TextBox (EM_SETCUEBANNER).</summary>
    internal static class Cue
    {
        [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        public static void Set(TextBox t, string cue)
        {
            if (t.Multiline) { new ToolTip().SetToolTip(t, cue); return; }
            EventHandler apply = null;
            apply = (s, e) => { try { SendMessage(t.Handle, 0x1501, (IntPtr)1, cue); } catch { } };
            if (t.IsHandleCreated) apply(t, EventArgs.Empty); else t.HandleCreated += apply;
        }
    }

    internal enum ButtonKind { Primary, Secondary, Ghost, Danger, Soft }

    /// <summary>Flat rounded button in the app's styles.</summary>
    internal sealed class FlatButton : Button
    {
        private bool _hover, _down;
        public ButtonKind Kind { get; set; }

        public FlatButton(string text, ButtonKind kind = ButtonKind.Secondary)
        {
            Text = text;
            Kind = kind;
            Font = kind == ButtonKind.Primary ? Ui.Strong : Ui.Body;
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            AutoSize = true;
            MinimumSize = new Size(0, 32);
            Padding = new Padding(10, 2, 10, 2);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { _down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { _down = false; Invalidate(); base.OnMouseUp(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent?.BackColor ?? Ui.Surface);
            Color bg, fg, border = Color.Empty;
            switch (Kind)
            {
                case ButtonKind.Primary: bg = _down ? Ui.AccentHover : _hover ? Ui.AccentHover : Ui.Accent; fg = Color.White; break;
                case ButtonKind.Danger: bg = _hover ? Color.FromArgb(0xA8, 0x1F, 0x1F) : Ui.Danger; fg = Color.White; break;
                case ButtonKind.Ghost: bg = _hover ? Ui.Hover : Color.Transparent; fg = Ui.Text; break;
                case ButtonKind.Soft: bg = _hover ? Color.FromArgb(0xE2, 0xE4, 0xFA) : Ui.AccentSoft; fg = Ui.AccentText; break;
                default: bg = _hover ? Ui.Hover : Ui.Surface; fg = Ui.Text; border = Ui.Border; break;
            }
            if (!Enabled) { fg = Color.FromArgb(0xA0, 0xA6, 0xB0); if (Kind == ButtonKind.Primary || Kind == ButtonKind.Danger) bg = Color.FromArgb(0xC9, 0xCB, 0xF0); }
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = Ui.Round(r, 6))
            {
                if (bg != Color.Transparent) using (var b = new SolidBrush(bg)) g.FillPath(b, path);
                if (border != Color.Empty) using (var p = new Pen(border)) g.DrawPath(p, path);
            }
            TextRenderer.DrawText(g, Text, Font, r, fg, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            if (Focused && ShowFocusCues)
                using (var p = new Pen(Ui.Accent) { DashStyle = DashStyle.Dot }) g.DrawRectangle(p, 2, 2, Width - 5, Height - 5);
        }
    }

    /// <summary>Rounded pill label (counts, states).</summary>
    internal sealed class Chip : Control
    {
        public Color Fill { get; set; } = Ui.Surface2;
        public Color Ink { get; set; } = Ui.Text2;

        public Chip(string text, Color? fill = null, Color? ink = null)
        {
            Text = text;
            if (fill.HasValue) Fill = fill.Value;
            if (ink.HasValue) Ink = ink.Value;
            Font = Ui.Small;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
            Size = Measure();
            Margin = new Padding(0, 2, 6, 2);
        }

        private Size Measure()
        {
            var s = TextRenderer.MeasureText(Text ?? "", Font);
            return new Size(s.Width + 16, 22);
        }

        protected override void OnTextChanged(EventArgs e) { Size = Measure(); Invalidate(); base.OnTextChanged(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.Clear(Parent?.BackColor ?? Ui.Surface);
            using (var p = Ui.Round(new Rectangle(0, 0, Width - 1, Height - 1), 10))
            using (var b = new SolidBrush(Fill)) e.Graphics.FillPath(b, p);
            TextRenderer.DrawText(e.Graphics, Text, Font, new Rectangle(0, 0, Width, Height), Ink,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        }
    }

    /// <summary>Coloured message strip (errors, verdicts, tips).</summary>
    internal sealed class Banner : Label
    {
        public Banner(string text, Color fill, Color ink)
        {
            Text = text; BackColor = fill; ForeColor = ink; Font = Ui.Body;
            AutoSize = false; Padding = new Padding(10, 7, 10, 7); Height = 34; Dock = DockStyle.Top;
        }

        public void Set(string text, Color fill, Color ink)
        {
            Text = text; BackColor = fill; ForeColor = ink;
            using (var g = CreateGraphics())
            {
                var w = Math.Max(100, Width - Padding.Horizontal);
                var s = TextRenderer.MeasureText(g, text ?? "", Font, new Size(w, 0), TextFormatFlags.WordBreak);
                Height = Math.Min(140, s.Height + Padding.Vertical + 2);
            }
        }
    }

    /// <summary>Top-level dialog footer: note on the left, buttons on the right.</summary>
    internal sealed class Footer : Panel
    {
        public readonly FlowLayoutPanel Buttons = new FlowLayoutPanel { Dock = DockStyle.Right, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, WrapContents = false, Padding = new Padding(0, 10, 12, 0) };
        public readonly Label Note = Ui.Label("", Ui.Small, Ui.Muted);

        public Footer()
        {
            Dock = DockStyle.Bottom; Height = 56; BackColor = Ui.Surface2;
            Note.Location = new Point(16, 20);
            Controls.Add(Buttons);
            Controls.Add(Note);
            Paint += (s, e) => { using (var p = new Pen(Ui.Border)) e.Graphics.DrawLine(p, 0, 0, Width, 0); };
        }

        public T Add<T>(T c) where T : Control { c.Margin = new Padding(6, 0, 0, 0); Buttons.Controls.Add(c); return c; }
    }
}
