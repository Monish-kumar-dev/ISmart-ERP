using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace ISmartDemo
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            if (args.Contains("--self-test")) { Ledger.Test(); Desk.TestWorkspace(); return; }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Desk());
        }
    }

    internal class Record
    {
        internal int Id;
        internal string Name, Status;
        internal decimal Value;
        internal DateTime Day;
    }

    internal class Ledger
    {
        internal static readonly string[] Pages = { "Overview", "Sales", "Purchase", "Production", "Attendance" };
        internal static readonly string[] Prefix = { "", "INV", "PO", "JOB", "ATT" };
        internal static readonly string[] Subject = { "", "Customer", "Supplier", "Part / job", "Employee" };
        internal static readonly string[] Measure = { "", "Invoice amount (₹)", "Order value (₹)", "Produced units", "Hours worked" };
        internal static readonly string[][] States = {
            new string[0], new[] { "Paid", "Pending" }, new[] { "Received", "Ordered" },
            new[] { "Completed", "In progress" }, new[] { "Present", "Absent" }
        };
        internal readonly List<Record>[] Data = Enumerable.Range(0, 5).Select(i => new List<Record>()).ToArray();
        internal readonly DateTime Today = DateTime.Today;
        internal Ledger()
        {
            string[][] sample = { new string[0],
                new[] { "Marina Fabrication", "Kaveri Motors", "Bluebay Tools", "Beacon Auto" },
                new[] { "Atlas Metals", "Northstar Fasteners", "Delta Steels", "Tidal Castings" },
                new[] { "Guide roller", "Bearing housing", "Mounting plate", "Drive shaft" },
                new[] { "Asha R", "Ravi S", "Priya N", "Karthik M" } };
            var rng = new Random(84);
            for (int d = 29; d >= 0; d--)
                for (int page = 1; page <= 4; page++)
                    for (int j = 0; j < (page == 4 ? 4 : 2); j++)
                    {
                        int status = page == 4 ? ((d + j * 3) % 11 == 0 ? 1 : 0) :
                            (d < 6 && (j + d + page) % 3 == 0 ? 1 : 0);
                        decimal amount = page == 4 ? (status == 1 ? 0 : rng.Next(7, 11)) :
                            page == 3 ? rng.Next(35, 230) : rng.Next(45, 370) * 100;
                        Add(page, sample[page][(d + j) % 4], Today.AddDays(-d), amount, States[page][status]);
                    }
        }

        internal Record Add(int page, string name, DateTime date, decimal value, string state, Record existing = null)
        {
            if (String.IsNullOrWhiteSpace(name) || !States[page].Contains(state) || date.Date > Today)
                throw new ArgumentException("Enter a name, valid status and date through today.");
            if (page == 4)
            {
                if (state == "Absent" ? value != 0 : value <= 0 || value > 24)
                    throw new ArgumentException("Enter 0 hours for absence or up to 24 hours for presence.");
            }
            else if (value <= 0 || (page == 3 && Decimal.Truncate(value) != value))
                throw new ArgumentException("Enter a positive value. Production requires whole units.");
            if (page == 4 && Data[page].Any(r => r != existing && r.Day == date.Date &&
                String.Equals(r.Name, name.Trim(), StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("This employee already has an entry for that day. Edit the existing row.");
            var row = existing ?? new Record { Id = Data[page].Count + 1 };
            row.Name = name.Trim(); row.Day = date.Date; row.Value = value; row.Status = state;
            if (existing == null) Data[page].Add(row);
            return row;
        }

        internal IEnumerable<Record> Range(int page, int days)
        {
            return Data[page].Where(r => r.Day >= Today.AddDays(1 - days) && r.Day <= Today);
        }

        internal decimal Total(int page, int days) { return Range(page, days).Sum(r => r.Value); }

        internal static void Test()
        {
            var data = new Ledger();
            if (data.Range(1, 7).Count() != 14 || data.Range(4, 1).Count() != 4) throw new Exception("Date range");
            decimal sales = data.Total(1, 7);
            var record = data.Add(1, "Test", data.Today, 100, "Paid");
            if (data.Total(1, 7) != sales + 100 || new Ledger().Total(1, 7) != sales) throw new Exception("Session");
            data.Add(1, "Test", data.Today.AddDays(-8), 75, "Paid", record);
            if (data.Total(1, 7) != sales || data.Data[1].Count != 61) throw new Exception("Edit");
            try { data.Add(4, "Test", data.Today, 8, "Absent"); }
            catch (ArgumentException) { return; }
            throw new Exception("Attendance validation");
        }
    }

    internal sealed partial class Desk : Form
    {
        private Ledger data;
        private bool dark, collapsed;
        private int active, days = 7, chartPage = 1;
        private readonly List<int> tabs = new List<int>();
        private readonly Dictionary<int, Panel> views = new Dictionary<int, Panel>();
        private readonly Dictionary<int, TextBox> filters = new Dictionary<int, TextBox>();
        private readonly Dictionary<int, DataGridView> tables = new Dictionary<int, DataGridView>();
        private readonly Dictionary<int, string> remembered = new Dictionary<int, string>();
        private readonly List<Button> nav = new List<Button>();
        private Panel body, rail;
        private FlowLayoutPanel strip;
        private Button openTabs;
        private static readonly Color Navy = Color.FromArgb(14, 32, 55);
        private static readonly Color Jade = Color.FromArgb(0, 111, 99);
        private Color Paper { get { return dark ? Color.FromArgb(15, 25, 41) : Color.FromArgb(241, 245, 249); } }
        private Color Surface { get { return dark ? Color.FromArgb(29, 45, 66) : Color.White; } }
        private Color Ink { get { return dark ? Color.WhiteSmoke : Navy; } }
        private Color Muted { get { return dark ? Color.FromArgb(182, 201, 219) : Color.FromArgb(76, 97, 120); } }
        private Color Accent { get { return dark ? Color.FromArgb(84, 222, 194) : Jade; } }
        private Color Hover { get { return dark ? Color.FromArgb(45, 70, 91) : Color.FromArgb(217, 242, 237); } }
        private static readonly CultureInfo India = CultureInfo.GetCultureInfo("en-IN");
        private static Font Face(float size, bool bold = false)
        {
            return new Font("Segoe UI", size, bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Pixel);
        }

        internal Desk()
        {
            Text = "ISmart ERP   /   Offline demo V6";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.None;
            MinimumSize = new Size(900, 620);
            ClientSize = new Size(Math.Min(1260, Screen.PrimaryScreen.WorkingArea.Width - 40),
                Math.Min(790, Screen.PrimaryScreen.WorkingArea.Height - 90));
            Font = Face(14);
            DoubleBuffered = true;
            Login();
        }

        private static void ClearControls(Control parent)
        {
            foreach (Control c in parent.Controls.Cast<Control>().ToArray()) c.Dispose();
        }

        private static T Put<T>(Control parent, T c, int x, int y, int w, int h) where T : Control
        {
            c.SetBounds(x, y, w, h);
            parent.Controls.Add(c);
            return c;
        }

        private static Label Caption(Control parent, string text, int x, int y, int w, int h, float size, Color color, bool bold = false)
        {
            return Put(parent, new Label { Text = text, ForeColor = color, BackColor = Color.Transparent,
                Font = Face(size, bold), AutoEllipsis = true, UseMnemonic = false, TextAlign = ContentAlignment.MiddleLeft }, x, y, w, h);
        }

        private Button ActionButton(Control parent, string text, int x, int y, int w, int h, Action action, bool primary = false)
        {
            var b = new Button { Text = text, UseMnemonic = false, Cursor = Cursors.Hand, FlatStyle = FlatStyle.Flat,
                Font = Face(14, true), BackColor = primary ? Jade : Surface, ForeColor = primary ? Color.White : Ink };
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(0, 86, 80) : Hover;
            b.Click += delegate { action(); };
            return Put(parent, b, x, y, w, h);
        }

        private void Login()
        {
            AcceptButton = null;
            ClearControls(this);
            data = null;
            DismissBrowser();
            favorites.Clear(); recentScreens.Clear();
            ResetScreens();
            views.Clear(); filters.Clear(); tables.Clear(); remembered.Clear(); tabs.Clear(); nav.Clear();
            days = 7; active = 0; chartPage = 1;
            BackColor = Paper;
            var box = Put(this, new Panel { BackColor = Surface }, (ClientSize.Width - 790) / 2, (ClientSize.Height - 416) / 2, 790, 416);
            box.Anchor = AnchorStyles.None;
            var left = Put(box, new Panel { BackColor = Navy }, 0, 0, 344, 416);
            left.Paint += delegate(object sender, PaintEventArgs e)
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var pen = new Pen(Color.FromArgb(65, 70, 222, 204), 2))
                    for (int i = 0; i < 16; i++) e.Graphics.DrawEllipse(pen, -80 + i * 14, 240 + i * 5, 360, 330);
            };
            Caption(left, "ISmart   /   ERP", 32, 34, 280, 36, 20, Color.White, true);
            Caption(left, "Manufacturing\nworkspace", 32, 119, 285, 100, 34, Color.White, true);
            Caption(left, "OFFLINE DEMO", 34, 224, 270, 30, 13, Color.Turquoise, true);
            Caption(box, "Welcome back", 386, 46, 350, 50, 30, Ink, true);
            Caption(box, "DEMO PROFILE", 387, 128, 335, 22, 12, Muted, true);
            Caption(box, "Operations manager", 387, 153, 340, 34, 19, Ink, true);
            Caption(box, "Fictional records only. Changes reset when you\nsign out or close the app.", 387, 205, 362, 58, 15, Muted);
            AcceptButton = ActionButton(box, "Enter demo    →", 387, 288, 358, 48, delegate
            {
                AcceptButton = null;
                data = new Ledger(); tabs.Add(0); Build();
            }, true);
            ActionButton(box, "Exit", 387, 346, 358, 36, Close);
        }

        private void Build()
        {
            bool restoreBrowser = browser != null;
            string module = restoreBrowser ? browser.Module : null;
            string term = restoreBrowser ? browser.FilterText : "";
            int group = restoreBrowser ? browser.Category : 0;
            DismissBrowser();
            RememberFields();
            foreach (var pair in filters) remembered[pair.Key] = pair.Value.Text;
            SuspendLayout();
            ClearControls(this);
            views.Clear(); filters.Clear(); tables.Clear(); nav.Clear();
            BackColor = Paper;
            int width = collapsed ? 76 : 198;
            rail = Put(this, new Panel { BackColor = Navy }, 0, 0, width, ClientSize.Height);
            rail.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            var menu = ActionButton(rail, collapsed ? "☰" : "☰    ISmart ERP", 10, 18, width - 20, 45,
                delegate { collapsed = !collapsed; Build(); });
            menu.BackColor = Navy; menu.ForeColor = Color.White; menu.FlatAppearance.MouseOverBackColor = Jade;
            menu.AccessibleName = "Toggle sidebar";
            Caption(rail, collapsed ? "DEMO" : "OFFLINE DEMO", 18, 78, width - 22, 24, 12, Color.Turquoise, true);
            MakeNavigation(width);
            var signout = ActionButton(rail, collapsed ? "Out" : "Sign out", 10, rail.Height - 64, width - 20, 40, delegate
            {
                if (MessageBox.Show(this, "Sign out and reset all demo entries?", "ISmart", MessageBoxButtons.YesNo) == DialogResult.Yes) Login();
            });
            signout.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            int x = width + 20, w = ClientSize.Width - width - 40;
            var find = new UnitMaster.UnitButton(this, this, "Search screens     Ctrl+K", "search", false, FindScreen);
            find.SetBounds(x, 16, 206, 40);
            openTabs = new UnitMaster.UnitButton(this, this, "Open tabs", "tabs", false, BrowseTabs);
            openTabs.SetBounds(x + 214, 16, 150, 40);
            var theme = new UnitMaster.UnitButton(this, this, dark ? "Light mode" : "Dark mode", dark ? "sun" : "moon", false,
                delegate { dark = !dark; Build(); });
            theme.SetBounds(x + w - 128, 16, 128, 40);
            theme.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            var today = Caption(this, data.Today.ToString("ddd, dd MMM yyyy"), x + w - 289, 16, 156, 40, 14, Muted);
            today.Anchor = theme.Anchor;
            today.Visible = w >= 670;
            theme.LocationChanged += delegate { today.Visible = theme.Left >= x + 542; };
            strip = Put(this, new FlowLayoutPanel { AutoScroll = true, WrapContents = false }, x, 66, w, 55);
            strip.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            body = Put(this, new Panel(), x, 124, w, ClientSize.Height - 140);
            body.Anchor = strip.Anchor | AnchorStyles.Bottom;
            ResumeLayout(true);
            body.SizeChanged += delegate { if (active == 0 && views.ContainsKey(0) && !views[0].IsDisposed && WindowState != FormWindowState.Minimized) Dashboard(); };
            foreach (int page in tabs.ToArray()) EnsureView(page);
            OpenPage(active);
            if (restoreBrowser)
            {
                Browse(module);
                browser.Restore(term, group);
            }
        }

        private void EnsureView(int page)
        {
            if (views.ContainsKey(page)) return;
            var panel = new Panel { Size = body.ClientSize, Dock = DockStyle.Fill, AutoScroll = true, Visible = false, BackColor = Paper };
            body.Controls.Add(panel); views[page] = panel;
            if (page >= FirstScreen) MakeScreen(panel, page);
            else if (page != 0) MakeTable(panel, page);
        }

        private void OpenPage(int page)
        {
            DismissBrowser();
            if (page > 0)
            {
                recentScreens.Remove(page);
                recentScreens.Insert(0, page);
                if (recentScreens.Count > 24) recentScreens.RemoveAt(24);
            }
            closedTabs.Remove(page);
            if (!tabs.Contains(page)) tabs.Add(page);
            openTabs.Text = "Open tabs   " + tabs.Count;
            active = page;
            EnsureView(page);
            foreach (var pair in views) pair.Value.Visible = pair.Key == page;
            views[page].BringToFront();
            if (page == 0) Dashboard();
            for (int i = 0; i < nav.Count; i++) nav[i].BackColor = (i == 0 ? active == 0 : active >= FirstScreen && Modules[i - 1] == ScreenInfo(active)[0]) ? Jade : Navy;
            strip.SuspendLayout();
            ClearControls(strip);
            Button current = null;
            foreach (int id in tabs)
            {
                int target = id;
                var tab = ActionButton(strip, PageName(id), 0, 0, id >= FirstScreen ? 182 : 110, 34, () => OpenPage(target), id == active);
                tab.AutoEllipsis = true;
                tab.AccessibleName = id < FirstScreen ? PageName(id) : ScreenInfo(id)[0] + " / " + PageName(id);
                if (id != 0) tab.MouseUp += delegate(object sender, MouseEventArgs e)
                {
                    if (e.Button == MouseButtons.Middle) ClosePage(target);
                };
                if (id == active) tab.Paint += PaintActiveTab;
                tab.Margin = new Padding(0, 0, id == 0 ? 6 : 0, 0);
                if (id == active) current = tab;
                if (id == 0) continue;
                var close = ActionButton(strip, "×", 0, 0, 26, 34, () => ClosePage(target), id == active);
                close.Margin = new Padding(0, 0, 6, 0);
                close.AccessibleName = "Close " + PageName(id);
            }
            strip.ResumeLayout(true);
            if (current != null) strip.ScrollControlIntoView(current);
        }

        private static void PaintActiveTab(object sender, PaintEventArgs e)
        {
            var tab = (Button)sender;
            using (var brush = new SolidBrush(Color.FromArgb(104, 238, 205)))
                e.Graphics.FillRectangle(brush, 12, tab.Height - 3, tab.Width - 24, 3);
        }

        private void ClosePage(int page)
        {
            if (page == 0 || !tabs.Contains(page)) return;
            RememberFields(page);
            if (filters.ContainsKey(page)) remembered[page] = filters[page].Text;
            int position = tabs.IndexOf(page);
            tabs.RemoveAt(position);
            int oldest = RememberClosed(closedTabs, page);
            if (oldest >= 0)
            {
                snapshots.Remove(oldest);
                remembered.Remove(oldest);
            }
            views[page].Dispose(); views.Remove(page); tables.Remove(page); filters.Remove(page);
            OpenPage(active == page ? tabs[Math.Min(position, tabs.Count - 1)] : active);
        }

        private string Amount(int page, decimal value)
        {
            return page <= 2 ? "₹" + value.ToString("N2", India) : value.ToString("0.##");
        }

        // Keep the animation timer local to the chart so resize and theme changes dispose it.
        private sealed class TrendChart : Panel
        {
            private readonly Timer reveal = new Timer { Interval = 16 };
            private readonly System.Diagnostics.Stopwatch elapsed = new System.Diagnostics.Stopwatch();
            private readonly decimal[] values;
            private readonly decimal peak;
            private readonly Desk app;
            private readonly int page;
            private readonly Label detail;
            private int hot = -1, pinned = -1;
            private float progress = 1;

            internal TrendChart(Desk owner, int metric, int length)
            {
                app = owner; page = metric;
                DoubleBuffered = true;
                BackColor = app.Surface;
                values = Enumerable.Range(0, length).Select(i => owner.data.Data[metric]
                    .Where(r => r.Day == owner.data.Today.AddDays(i + 1 - length)).Sum(r => r.Value)).ToArray();
                peak = Math.Max(1m, values.Max());
                detail = Caption(this, "", 16, 207, 110, 32, 14, app.Muted);
                Resize += delegate { detail.Width = Math.Max(1, Width - 32); };
                Describe();
                reveal.Tick += delegate
                {
                    double remaining = Math.Max(0, 1 - elapsed.Elapsed.TotalMilliseconds / 310);
                    progress = (float)(1 - remaining * remaining * remaining);
                    if (remaining <= 0) reveal.Stop();
                    Invalidate();
                };
                if (SystemInformation.IsMenuAnimationEnabled)
                {
                    progress = 0;
                    elapsed.Start();
                    reveal.Start();
                }
            }

            private void Describe()
            {
                int i = hot >= 0 ? hot : pinned;
                detail.Text = i < 0 ? "Hover to preview a day   ·   Click to pin its total" :
                    app.data.Today.AddDays(i + 1 - values.Length).ToString("ddd, dd MMM yyyy") + "    /    " +
                    Ledger.Pages[page] + "    " + app.Amount(page, values[i]) +
                    (page == 3 ? " units" : page == 4 ? " hours" : "") + (i == pinned ? "    ·    Pinned" : "");
                Invalidate();
            }

            private int DayAt(Point p)
            {
                if (p.X < 18 || p.X >= Width - 18 || p.Y < 50 || p.Y > 205) return -1;
                return (p.X - 18) * values.Length / (Width - 36);
            }

            protected override void OnMouseMove(MouseEventArgs e)
            {
                base.OnMouseMove(e);
                int day = DayAt(e.Location);
                if (day == hot) return;
                hot = day;
                Cursor = hot < 0 ? Cursors.Default : Cursors.Hand;
                Describe();
            }

            protected override void OnMouseLeave(EventArgs e)
            {
                base.OnMouseLeave(e);
                hot = -1;
                Describe();
            }

            protected override void OnMouseClick(MouseEventArgs e)
            {
                base.OnMouseClick(e);
                int day = DayAt(e.Location);
                if (day < 0 || e.Button != MouseButtons.Left) return;
                pinned = pinned == day ? -1 : day;
                Describe();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                if (Width < 200) return;
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                float step = (Width - 36f) / values.Length;
                using (var tint = new SolidBrush(app.Muted))
                using (var font = Face(12))
                using (var line = new Pen(app.Paper))
                {
                    for (int k = 0; k <= 4; k++) g.DrawLine(line, 18, 177 - 28*k, Width - 18, 177 - 28*k);
                    for (int i = 0; i < values.Length; i++)
                    {
                        int h = (int)Math.Round((float)(values[i] / peak) * 112 * progress);
                        int center = (int)(18 + (i + .5f) * step);
                        int barWidth = Math.Min(72, (int)(step * .68f));
                        bool selected = i == hot || i == pinned;
                        Color color = selected ? (app.dark ? Color.LightSkyBlue : Color.FromArgb(40, 99, 196)) : app.Accent;
                        if (h > 0)
                        {
                            var rect = new Rectangle(center - barWidth / 2, 177 - h, barWidth, h);
                            using (var brush = new LinearGradientBrush(rect, color, Color.FromArgb(165, color), 90f))
                            {
                                if (h < 4 || barWidth < 4) g.FillRectangle(brush, rect);
                                else using (var path = ScreenBrowser.Round(rect, Math.Min(6, Math.Min(h, barWidth) / 2)))
                                    g.FillPath(brush, path);
                            }
                        }
                        if (values.Length == 7 || i % 5 == 0 || i == values.Length - 1)
                            g.DrawString(app.data.Today.AddDays(i + 1 - values.Length).ToString("dd"), font, tint, center - 7, 182);
                    }
                }
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing) reveal.Dispose();
                base.Dispose(disposing);
            }
        }

        private void Dashboard()
        {
            var panel = views[0];
            panel.SuspendLayout();
            panel.AutoScrollPosition = Point.Empty;
            ClearControls(panel);
            int width = Math.Max(590, body.ClientSize.Width - 22);
            Caption(panel, "Operations overview", 0, 0, width - 216, 42, 24, Ink, true);
            ActionButton(panel, "7 days", width - 200, 2, 94, 36, delegate { days = 7; Dashboard(); }, days == 7);
            ActionButton(panel, "30 days", width - 100, 2, 100, 36, delegate { days = 30; Dashboard(); }, days == 30);
            string[] labels = { "", "Sales invoiced", "Purchase orders", "Units produced", "Attendance hours" };
            int cols = width < 850 ? 2 : 4, cell = (width + 12) / cols;
            for (int i = 1; i <= 4; i++)
            {
                int page = i;
                var card = Put(panel, new Panel { BackColor = Surface }, (i - 1) % cols * cell, 58 + (i - 1) / cols * 117, cell - 12, 105);
                Caption(card, labels[i], 15, 7, cell - 36, 25, 14, Muted, true);
                Caption(card, Amount(i, data.Total(i, days)), 15, 32, cell - 36, 37, cell < 245 ? 18 : 22, Ink, true);
                var go = ActionButton(card, "Open " + Ledger.Pages[i] + "   →", 10, 69, cell - 30, 30, () => OpenPage(page));
                go.TextAlign = ContentAlignment.MiddleLeft; go.ForeColor = Accent;
            }
            int y = 58 + 4 / cols * 117;
            var chart = Put(panel, new TrendChart(this, chartPage, days), 0, y, width, 248);
            Caption(chart, "Daily totals", 16, 10, width - 454, 33, 17, Ink, true);
            for (int i = 1; i <= 4; i++)
            {
                int selected = i;
                ActionButton(chart, Ledger.Pages[i], width - 434 + (i - 1) * 106, 10, 102, 32,
                    delegate { chartPage = selected; Dashboard(); }, i == chartPage);
            }
            y += 262;
            Caption(panel, "Needs attention   /   All demo records", 0, y, width, 36, 17, Ink, true);
            for (int i = 1; i <= 3; i++)
            {
                int target = i;
                string state = Ledger.States[i][1];
                int count = data.Data[i].Count(row => row.Status == state);
                var btn = ActionButton(panel, Ledger.Pages[i] + "    ·    " + state + "  (" + count + ")", 0, y + 40 + (i - 1) * 45,
                    width, 39, delegate { OpenPage(target); filters[target].Text = state; });
                btn.TextAlign = ContentAlignment.MiddleLeft;
            }
            panel.ResumeLayout(true);
        }

        private void MakeTable(Panel parent, int page)
        {
            int width = body.ClientSize.Width;
            Caption(parent, Ledger.Pages[page], 0, 0, 300, 40, 25, Ink, true);
            var add = ActionButton(parent, "+   New entry", width - 151, 0, 150, 39, () => Edit(page, null), true);
            add.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            var query = Put(parent, new TextBox { Font = Face(17), BackColor = Surface, ForeColor = Ink,
                AccessibleName = "Filter rows" }, 0, 58, 265, 32);
            filters[page] = query;
            ActionButton(parent, "Clear", 273, 56, 76, 31, query.Clear);
            var edit = ActionButton(parent, "Edit selected", width - 151, 53, 150, 36, () => EditSelected(page));
            edit.Anchor = add.Anchor;
            var table = Put(parent, new DataGridView {
                BackgroundColor = Surface, GridColor = Paper, BorderStyle = BorderStyle.None,
                ReadOnly = true, MultiSelect = false, RowHeadersVisible = false,
                AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToOrderColumns = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, EnableHeadersVisualStyles = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect, ColumnHeadersHeight = 40
            }, 0, 103, width - 1, Math.Max(210, body.Height - 144));
            tables[page] = table;
            table.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
            table.DefaultCellStyle.BackColor = Surface; table.DefaultCellStyle.ForeColor = Ink;
            table.DefaultCellStyle.SelectionBackColor = Jade; table.DefaultCellStyle.SelectionForeColor = Color.White;
            table.ColumnHeadersDefaultCellStyle.BackColor = Navy; table.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            table.ColumnHeadersDefaultCellStyle.SelectionBackColor = Navy;
            table.RowTemplate.Height = 36;
            table.Columns.Add("Ref", "Reference"); table.Columns.Add("Date", "Date");
            table.Columns.Add("Subject", Ledger.Subject[page]); table.Columns.Add("Value", Ledger.Measure[page]);
            table.Columns.Add("Status", "Status");
            table.Columns[1].ValueType = typeof(DateTime); table.Columns[1].DefaultCellStyle.Format = "dd MMM yyyy";
            table.Columns[2].FillWeight = 155;
            table.Columns[3].ValueType = typeof(decimal);
            table.Columns[3].DefaultCellStyle.Format = page <= 2 ? "N2" : "0.##";
            table.Columns[3].DefaultCellStyle.FormatProvider = India;
            table.Columns[3].FillWeight = 135;
            table.CellDoubleClick += delegate(object sender, DataGridViewCellEventArgs e) { if (e.RowIndex >= 0) EditSelected(page); };
            var count = Caption(parent, "", 0, table.Bottom + 3, width - 6, 35, 14, Muted);
            count.Anchor = AnchorStyles.Left | AnchorStyles.Bottom | AnchorStyles.Right;
            table.Tag = count;
            query.TextChanged += delegate { Reload(page); };
            if (remembered.ContainsKey(page)) query.Text = remembered[page];
            Reload(page);
        }

        private void Reload(int page)
        {
            string term = filters[page].Text.Trim();
            var table = tables[page]; table.Rows.Clear();
            decimal sum = 0;
            foreach (var row in data.Data[page].OrderByDescending(r => r.Day).ThenByDescending(r => r.Id))
            {
                string id = Ledger.Prefix[page] + "-" + row.Id.ToString("0000");
                if ((id + " " + row.Name + " " + row.Status + " " + row.Day.ToString("dd MMM yyyy") + " " + row.Value)
                    .IndexOf(term, StringComparison.OrdinalIgnoreCase) < 0) continue;
                var gridRow = new DataGridViewRow { Tag = row, Height = 36 };
                gridRow.CreateCells(table, id, row.Day, row.Name, row.Value, row.Status);
                table.Rows.Add(gridRow);
                sum += row.Value;
            }
            ((Label)table.Tag).Text = table.Rows.Count + " records     /     Total   " + Amount(page, sum) + "     /     Demo data";
        }

        private void EditSelected(int page)
        {
            var selected = tables[page].CurrentRow;
            if (selected != null) Edit(page, (Record)selected.Tag);
        }

        private Form Dialog(string title, int height)
        {
            return new Form { Text = title, ClientSize = new Size(454, height), BackColor = Paper,
                ForeColor = Ink, Font = Face(15), StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog, ShowInTaskbar = false, MaximizeBox = false, MinimizeBox = false };
        }

        private void Edit(int page, Record original)
        {
            using (var box = Dialog(Ledger.Pages[page] + (original == null ? "   /   New entry" : "   /   Edit"), 405))
            {
                string[] labels = { Ledger.Subject[page], "Date", Ledger.Measure[page], "Status" };
                for (int i = 0; i < 4; i++) Caption(box, labels[i], 24, 14 + i * 77, 406, 27, 14, Ink, true);
                var name = Put(box, new TextBox { MaxLength = 64, Text = original == null ? "" : original.Name }, 24, 43, 406, 30);
                var date = Put(box, new DateTimePicker { Format = DateTimePickerFormat.Short, MaxDate = data.Today,
                    Value = original == null ? data.Today : original.Day }, 24, 120, 406, 30);
                var value = Put(box, new NumericUpDown { Maximum = page == 4 ? 24 : 999999999,
                    DecimalPlaces = page == 3 ? 0 : 2, ThousandsSeparator = true,
                    Value = original == null ? (page == 4 ? 8 : 0) : original.Value }, 24, 197, 406, 30);
                var status = Put(box, new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList }, 24, 274, 406, 30);
                status.Items.AddRange(Ledger.States[page]);
                status.SelectedItem = original == null ? Ledger.States[page][0] : original.Status;
                status.SelectedIndexChanged += delegate
                {
                    if (page == 4) { value.Enabled = status.SelectedIndex == 0; value.Value = value.Enabled ? 8 : 0; }
                };
                value.Enabled = page != 4 || status.SelectedIndex == 0;
                box.CancelButton = ActionButton(box, "Cancel", 24, 336, 135, 43, box.Close);
                box.AcceptButton = ActionButton(box, "Save demo entry", 175, 336, 255, 43, delegate
                {
                    try
                    {
                        string state = (string)status.SelectedItem;
                        data.Add(page, name.Text, date.Value, value.Value, state, original);
                        box.DialogResult = DialogResult.OK;
                    }
                    catch (ArgumentException ex) { MessageBox.Show(box, ex.Message, "Check entry"); }
                }, true);
                if (box.ShowDialog(this) == DialogResult.OK) { filters[page].Clear(); Reload(page); }
            }
        }

        private void FindScreen() { Browse(null); }

        protected override bool ProcessCmdKey(ref Message msg, Keys key)
        {
            if (data != null)
            {
                if (key == (Keys.Control | Keys.Shift | Keys.A)) { BrowseTabs(); return true; }
                if (key == (Keys.Control | Keys.Shift | Keys.T))
                {
                    if (closedTabs.Count > 0) OpenPage(closedTabs[0]);
                    return true;
                }
                if (key == (Keys.Control | Keys.K)) { FindScreen(); return true; }
                if (key == (Keys.Control | Keys.W)) { if (browser != null) OpenPage(active); else ClosePage(active); return true; }
                if (key == (Keys.Control | Keys.Tab) || key == (Keys.Control | Keys.Shift | Keys.Tab))
                {
                    int step = (key & Keys.Shift) == 0 ? 1 : -1;
                    OpenPage(tabs[(tabs.IndexOf(active) + step + tabs.Count) % tabs.Count]); return true;
                }
            }
            return base.ProcessCmdKey(ref msg, key);
        }
    }
}
