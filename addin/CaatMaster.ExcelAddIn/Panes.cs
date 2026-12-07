using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Creates the task panes once per Excel session and toggles them.</summary>
    internal static class TaskPanes
    {
        private static CustomTaskPane _steps, _ai;

        public static bool StepsVisible => _steps != null && _steps.Visible;
        public static bool AiVisible => _ai != null && _ai.Visible;

        public static void ToggleSteps(bool show)
        {
            if (_steps == null)
            {
                _steps = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(StepsPane), "CaatMaster · Dataset");
                _steps.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                _steps.Width = 360;
                _steps.VisibleStateChange += p => Ribbon.Invalidate();
            }
            _steps.Visible = show;
            if (show) (_steps.ContentControl as StepsPane)?.Reload();
        }

        public static void ToggleAi(bool show)
        {
            if (_ai == null)
            {
                _ai = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(AiPane), "CaatMaster · Assistant");
                _ai.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                _ai.Width = 420;
                _ai.VisibleStateChange += p => Ribbon.Invalidate();
            }
            _ai.Visible = show;
            if (show) (_ai.ContentControl as AiPane)?.RefreshStatus();
        }
    }

    /// <summary>Active dataset, its applied steps (switch off, reorder, delete,
    /// open the test report) and dataset actions.</summary>
    [ComVisible(true)]
    public class StepsPane : UserControl
    {
        private readonly ComboBox _dataset = Ui.Combo(new string[0]);
        private readonly Label _info = Ui.Label("", Ui.Small, Ui.Muted);
        private readonly FlowLayoutPanel _list = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true, BackColor = Ui.Surface, Padding = new Padding(12, 6, 6, 12) };
        private bool _loading;

        public StepsPane()
        {
            BackColor = Ui.Surface;
            Font = Ui.Body;
            var top = new Panel { Dock = DockStyle.Top, Height = 138, Padding = new Padding(12, 10, 12, 0), BackColor = Ui.Surface };
            var lbl = Ui.Label("Dataset", Ui.Small, Ui.Muted); lbl.Location = new Point(12, 8);
            _dataset.Location = new Point(12, 28);
            _dataset.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            _info.Location = new Point(12, 60);
            var actions = new FlowLayoutPanel { Location = new Point(8, 82), AutoSize = true, WrapContents = true, BackColor = Ui.Surface };
            var show = new FlatButton("Show data", ButtonKind.Soft);
            var add = new FlatButton("Add step…", ButtonKind.Primary);
            var more = new FlatButton("More ▾", ButtonKind.Ghost);
            actions.Controls.Add(add); actions.Controls.Add(show); actions.Controls.Add(more);
            top.Controls.AddRange(new Control[] { lbl, _dataset, _info, actions });
            top.Resize += (s, e) => _dataset.Width = top.Width - 24;
            top.Paint += (s, e) => { using (var p = new Pen(Ui.Border)) e.Graphics.DrawLine(p, 0, top.Height - 1, top.Width, top.Height - 1); };
            Controls.Add(_list);
            Controls.Add(top);

            _dataset.SelectedIndexChanged += (s, e) =>
            {
                if (_loading || _dataset.SelectedIndex < 0) return;
                var ids = AddIn.State.Datasets.Keys.ToList();
                if (_dataset.SelectedIndex < ids.Count) { AddIn.State.ActiveDatasetId = ids[_dataset.SelectedIndex]; Ribbon.Invalidate(); LoadSteps(); }
            };
            show.Click += (s, e) => Commands.ShowActiveDataset();
            add.Click += (s, e) => Commands.FindOperation();
            var menu = new ContextMenuStrip { Font = Ui.Body, ShowImageMargin = false };
            menu.Items.Add("Rename…", null, (s, e) => Commands.RenameDataset());
            menu.Items.Add("Duplicate", null, (s, e) => Commands.DuplicateDataset());
            menu.Items.Add("Refresh from source file", null, (s, e) => Commands.RefreshFromSource());
            menu.Items.Add("Save full dataset as file…", null, (s, e) => Commands.ExportDatasetFile());
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Delete dataset", null, (s, e) => Commands.DeleteDataset());
            more.Click += (s, e) => menu.Show(more, new Point(0, more.Height));
            AddIn.Changed += OnChanged;
            Disposed += (s, e) => AddIn.Changed -= OnChanged;
            Reload();
        }

        private void OnChanged()
        {
            if (IsDisposed) return;
            if (InvokeRequired) { try { BeginInvoke((Action)Reload); } catch { } } else Reload();
        }

        public void Reload()
        {
            _loading = true;
            _dataset.Items.Clear();
            foreach (var d in AddIn.State.Datasets.Values) _dataset.Items.Add($"{Json.Str(d, "name")}   ·   {Json.Int(d, "rows"):N0} rows");
            var ix = AddIn.State.Datasets.Keys.ToList().IndexOf(AddIn.State.ActiveDatasetId ?? "");
            if (ix >= 0) _dataset.SelectedIndex = ix;
            _loading = false;
            LoadSteps();
        }

        private void LoadSteps()
        {
            var ds = AddIn.State.Active;
            _list.Controls.Clear();
            if (ds == null)
            {
                _info.Text = "Load a table (CaatMaster › Load Selection) to start.";
                return;
            }
            _info.Text = $"{Json.Int(ds, "rows"):N0} rows · {Json.Arr(Json.Get(ds, "columns")).Length} columns · {Json.Int(ds, "steps")} steps";
            var id = Json.Str(ds, "dataset_id");
            Task.Run(async () =>
            {
                object steps;
                try { steps = await AddIn.Engine.CallAsync("steps", Commands.P("dataset_id", id)).ConfigureAwait(false); }
                catch { return; }
                if (IsDisposed) return;
                try { BeginInvoke((Action)(() => { if (AddIn.State.ActiveDatasetId == id) Render(id, ds, Json.Objects(steps).ToList()); })); } catch { }
            });
        }

        private void Render(string id, Dictionary<string, object> ds, List<Dictionary<string, object>> steps)
        {
            _list.SuspendLayout();
            _list.Controls.Clear();
            var src = Json.Obj(Json.Get(ds, "source"));
            var srcText = src == null ? "" : Json.Str(src, "kind") == "excel"
                ? $"{Json.Str(src, "sheet")}!{Json.Str(src, "address")}" : Json.Str(src, "path", Json.Str(src, "kind"));
            _list.Controls.Add(StepCard(0, "Source", srcText, true, false, false, id, true, steps.Count == 0));
            foreach (var s in steps)
                _list.Controls.Add(StepCard(Json.Int(s, "step"), Json.Str(s, "display_name"), Json.Str(s, "description"),
                    Json.Bool(s, "enabled", true), Json.Bool(s, "has_report"), true, id, false, Json.Int(s, "step") == steps.Count));
            _list.ResumeLayout();
        }

        private Control StepCard(int n, string title, string detail, bool enabled, bool report, bool editable, string id, bool source, bool last)
        {
            int w = Math.Max(220, _list.ClientSize.Width - 24);
            var card = new Panel { Width = w, Height = 58, Margin = new Padding(0, 0, 0, 4), BackColor = Ui.Surface };
            var dot = new Label
            {
                Text = source ? "●" : n.ToString(), Font = Ui.Small, TextAlign = ContentAlignment.MiddleCenter, Size = new Size(24, 24),
                Location = new Point(0, 4), BackColor = last ? Ui.Accent : Ui.Surface2, ForeColor = last ? Color.White : Ui.Text2,
            };
            var t = new Label { Text = title, Font = Ui.Strong, ForeColor = enabled ? Ui.Text : Ui.Muted, AutoEllipsis = true, Location = new Point(34, 3), Size = new Size(w - 34, 20) };
            if (!enabled) t.Font = new Font(Ui.Strong, FontStyle.Bold | FontStyle.Strikeout);
            var d = new Label { Text = detail, Font = Ui.Small, ForeColor = Ui.Muted, AutoEllipsis = true, Location = new Point(34, 22), Size = new Size(w - 34, 16) };
            card.Controls.AddRange(new Control[] { dot, t, d });
            new ToolTip().SetToolTip(d, detail);
            if (editable)
            {
                var bar = new FlowLayoutPanel { Location = new Point(30, 37), AutoSize = true, WrapContents = false, BackColor = Ui.Surface, Visible = false };
                Func<string, string, Action, LinkLabel> link = (text, tip, act) =>
                {
                    var l = new LinkLabel { Text = text, AutoSize = true, LinkColor = Ui.AccentText, ActiveLinkColor = Ui.Accent, LinkBehavior = LinkBehavior.HoverUnderline, Font = Ui.Small, Margin = new Padding(4, 0, 6, 0) };
                    l.LinkClicked += (s, e) => act();
                    new ToolTip().SetToolTip(l, tip);
                    return l;
                };
                if (report) bar.Controls.Add(link("Report", "Open this test's report", () => Commands.OpenStepReport(id, n)));
                bar.Controls.Add(link(enabled ? "Turn off" : "Turn on", "Skip this step without deleting it", () => Commands.StepAction("set_step_enabled", id, n, "enabled", !enabled)));
                bar.Controls.Add(link("Up", "Move earlier", () => Commands.StepAction("move_step", id, n, "delta", -1)));
                bar.Controls.Add(link("Down", "Move later", () => Commands.StepAction("move_step", id, n, "delta", 1)));
                bar.Controls.Add(link("Delete", "Remove this step and replay the rest", () => Commands.StepAction("delete_step", id, n, null, null)));
                card.Controls.Add(bar);
                EventHandler showBar = (s, e) => bar.Visible = true;
                EventHandler hideBar = (s, e) => { if (!card.ClientRectangle.Contains(card.PointToClient(Cursor.Position))) bar.Visible = false; };
                foreach (Control c in new Control[] { card, t, d, dot, bar }) { c.MouseEnter += showBar; c.MouseLeave += hideBar; }
                if (report) bar.Visible = true;
            }
            return card;
        }
    }

    /// <summary>The AI assistant as a task pane. Answers use the real data;
    /// steps and datasets it proposes change nothing until you approve them.</summary>
    [ComVisible(true)]
    public class AiPane : UserControl
    {
        private readonly FlowLayoutPanel _chat = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true, BackColor = Ui.Surface, Padding = new Padding(12, 10, 8, 10) };
        private readonly TextBox _input = Ui.TextBox("", "", multiline: true);
        private readonly FlatButton _send = new FlatButton("Send", ButtonKind.Primary);
        private readonly Label _status = Ui.Label("", Ui.Small, Ui.Muted);
        private bool _busy;

        public AiPane()
        {
            BackColor = Ui.Surface;
            Font = Ui.Body;
            var top = new Panel { Dock = DockStyle.Top, Height = 54, BackColor = Ui.Surface, Padding = new Padding(12, 8, 12, 0) };
            var title = Ui.Label("Assistant", Ui.Heading); title.Location = new Point(12, 6);
            _status.Location = new Point(13, 30);
            var settings = new FlatButton("Providers", ButtonKind.Ghost) { Anchor = AnchorStyles.Top | AnchorStyles.Right };
            var clear = new FlatButton("Clear", ButtonKind.Ghost) { Anchor = AnchorStyles.Top | AnchorStyles.Right };
            top.Controls.AddRange(new Control[] { title, _status, settings, clear });
            top.Resize += (s, e) => { settings.Location = new Point(top.Width - settings.Width - clear.Width - 16, 10); clear.Location = new Point(top.Width - clear.Width - 10, 10); };
            top.Paint += (s, e) => { using (var p = new Pen(Ui.Border)) e.Graphics.DrawLine(p, 0, top.Height - 1, top.Width, top.Height - 1); };
            settings.Click += (s, e) => { Commands.AiProviders(); RefreshStatus(); };
            clear.Click += (s, e) => { _chat.Controls.Clear(); Intro(); Commands.Fire("ai_clear"); };

            var bottom = new Panel { Dock = DockStyle.Bottom, Height = 110, Padding = new Padding(12, 8, 12, 12), BackColor = Ui.Surface };
            _input.Dock = DockStyle.Fill;
            _input.Font = Ui.Body;
            var row = new Panel { Dock = DockStyle.Bottom, Height = 38, BackColor = Ui.Surface };
            var note = Ui.Label("Enter sends · Shift+Enter new line", Ui.Small, Ui.Muted); note.Location = new Point(0, 12);
            _send.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            row.Controls.Add(note); row.Controls.Add(_send);
            row.Resize += (s, e) => _send.Location = new Point(row.Width - _send.Width, 4);
            bottom.Controls.Add(_input);
            bottom.Controls.Add(row);
            Controls.Add(_chat);
            Controls.Add(bottom);
            Controls.Add(top);
            _send.Click += (s, e) => Send(_input.Text);
            _input.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter && !e.Shift) { e.SuppressKeyPress = true; Send(_input.Text); } };
            _chat.Resize += (s, e) => { foreach (Control c in _chat.Controls) c.Width = BubbleWidth(c); };
            Intro();
            RefreshStatus();
        }

        private int BubbleWidth(Control c) => Math.Max(200, _chat.ClientSize.Width - 30);

        public void RefreshStatus()
        {
            Task.Run(async () =>
            {
                try
                {
                    var st = await AddIn.Engine.CallObjectAsync("ai_status").ConfigureAwait(false);
                    BeginInvoke((Action)(() => _status.Text = Json.Bool(st, "configured") ? Json.Str(st, "label") : "Not connected · click Providers"));
                }
                catch { }
            });
        }

        private void Intro()
        {
            Add(Bubble("Ask about any loaded dataset. Answers use the real figures and read-only queries the assistant runs itself; anything that would change your data is shown to you first.", Ui.Text2));
            foreach (var q in new[] { "Summarise the active dataset", "Which rows look unusual, and why?", "Chart the totals by month", "Are there duplicate payments?" })
            {
                var chip = new FlatButton(q, ButtonKind.Secondary) { Margin = new Padding(0, 0, 0, 6) };
                chip.Click += (s, e) => Send(q);
                Add(chip, autoWidth: false);
            }
        }

        private Control Bubble(string text, Color color, bool user = false)
        {
            var l = new Label
            {
                Text = text, Font = Ui.Body, ForeColor = user ? Color.White : color, AutoSize = true,
                MaximumSize = new Size(BubbleWidth(null), 0), Padding = user ? new Padding(10, 7, 10, 7) : new Padding(0, 2, 0, 2),
                BackColor = user ? Ui.Accent : Ui.Surface, Margin = new Padding(user ? 40 : 0, 4, 0, 6),
            };
            return l;
        }

        private void Add(Control c, bool autoWidth = true)
        {
            if (!autoWidth) { _chat.Controls.Add(c); }
            else
            {
                if (!(c is Label)) c.Width = BubbleWidth(c);
                _chat.Controls.Add(c);
            }
            _chat.ScrollControlIntoView(c);
        }

        private void Send(string message)
        {
            message = (message ?? "").Trim();
            if (message.Length == 0 || _busy) return;
            _input.Clear();
            Add(Bubble(message, Ui.Text, user: true));
            var typing = Bubble("Working with your data…", Ui.Muted);
            Add(typing);
            _busy = true; _send.Enabled = false;
            var ds = AddIn.State.ActiveDatasetId;
            Task.Run(async () =>
            {
                Dictionary<string, object> r = null; string err = null;
                try { r = await AddIn.Engine.CallObjectAsync("ai_chat", Commands.P("message", message, "dataset_id", ds)).ConfigureAwait(false); }
                catch (Exception ex) { err = ex.InnerException?.Message ?? ex.Message; }
                try
                {
                    BeginInvoke((Action)(() =>
                    {
                        _chat.Controls.Remove(typing);
                        _busy = false; _send.Enabled = true;
                        if (err != null) Add(Bubble(err, Ui.Danger)); else Render(r);
                    }));
                }
                catch { }
            });
        }

        private void Render(Dictionary<string, object> r)
        {
            var kind = Json.Str(r, "kind");
            var text = Json.Str(r, "text");
            if (text.Length > 0) Add(Bubble(StripMarkdown(text), Ui.Text));
            if (Json.Str(r, "sql").Length > 0 && kind == "answer")
                Add(new Label { Text = Json.Str(r, "sql"), Font = Ui.Mono, ForeColor = Ui.Text2, BackColor = Ui.Surface2, AutoSize = true, MaximumSize = new Size(BubbleWidth(null), 0), Padding = new Padding(8), Margin = new Padding(0, 0, 0, 8) });
            if (kind == "operation") Add(OperationCard(r));
            else if (kind == "dataset") Add(DatasetCard(r));
            else if (kind == "chart") Add(ChartCard(r));
        }

        private static string StripMarkdown(string s) => s.Replace("**", "").Replace("`", "");

        private Panel Card(string chip, string title, string detail)
        {
            var p = new Panel { Height = 120, BackColor = Ui.Surface, Margin = new Padding(0, 0, 0, 10), Padding = new Padding(12) };
            p.Paint += (s, e) => { using (var pen = new Pen(Ui.Accent)) e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1); };
            var c = new Chip(chip, Ui.AccentSoft, Ui.AccentText) { Location = new Point(12, 10) };
            var t = Ui.Label(title, Ui.Strong); t.Location = new Point(12, 38);
            var d = new Label { Text = detail, Font = Ui.Small, ForeColor = Ui.Text2, AutoEllipsis = true, Location = new Point(12, 60), Size = new Size(360, 18), Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top };
            p.Controls.AddRange(new Control[] { c, t, d });
            return p;
        }

        private Control OperationCard(Dictionary<string, object> r)
        {
            var p = Card("Proposed step", Json.Str(r, "display_name"), Json.Str(r, "description"));
            var go = new FlatButton("Review & apply", ButtonKind.Primary) { Location = new Point(12, 82) };
            var no = new FlatButton("Dismiss") { Location = new Point(140, 82) };
            go.Click += (s, e) =>
            {
                var applied = Commands.RunOperation(Json.Str(r, "operation_id"), Json.Obj(Json.Get(r, "params")));
                if (applied) { go.Enabled = no.Enabled = false; go.Text = "Applied"; Commands.Fire("ai_note", "text", "the auditor approved and applied the proposed " + Json.Str(r, "display_name")); }
            };
            no.Click += (s, e) => { go.Enabled = no.Enabled = false; Commands.Fire("ai_note", "text", "the auditor dismissed the proposed " + Json.Str(r, "display_name")); };
            p.Controls.Add(go); p.Controls.Add(no);
            return p;
        }

        private Control DatasetCard(Dictionary<string, object> r)
        {
            var p = Card("Proposed dataset", Json.Str(r, "name"), $"{Json.Int(r, "rows"):N0} rows · {Json.Str(r, "sql")}");
            var go = new FlatButton("Create dataset", ButtonKind.Primary) { Location = new Point(12, 82) };
            var no = new FlatButton("Dismiss") { Location = new Point(140, 82) };
            go.Click += (s, e) =>
            {
                go.Enabled = no.Enabled = false;
                Commands.CreateAiDataset(Json.Str(r, "proposal_id"), Json.Str(r, "name"));
                go.Text = "Created";
            };
            no.Click += (s, e) => { go.Enabled = no.Enabled = false; };
            p.Controls.Add(go); p.Controls.Add(no);
            return p;
        }

        private Control ChartCard(Dictionary<string, object> r)
        {
            var path = Json.Str(r, "image_path");
            var host = new Panel { Height = 270, BackColor = Ui.Surface, Margin = new Padding(0, 0, 0, 10) };
            var pic = new PictureBox { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.White };
            try { using (var img = Image.FromFile(path)) pic.Image = new Bitmap(img); } catch { }
            var insert = new FlatButton("Insert into sheet", ButtonKind.Soft) { Dock = DockStyle.Bottom };
            insert.Click += (s, e) => Commands.InsertPicture(path);
            host.Controls.Add(pic); host.Controls.Add(insert);
            return host;
        }
    }
}
