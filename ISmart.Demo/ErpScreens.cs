using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace ISmartDemo
{
    internal sealed partial class Desk
    {
        private const int FirstScreen = 5;
        private static readonly string[] Modules = {
            "Marketing", "Purchase", "Stores", "Production", "Quality", "Payroll", "Accounts",
            "GST Taxation", "Maintenance", "Admin", "Costing", "Project", "NPD", "R&D",
            "User Profile", "Task", "Budget", "Dashboard", "MIS"
        };
        private static readonly string[][] Index = ErpCatalog.Index.Select(s => s.Split('|')).ToArray();
        private readonly Dictionary<int, Dictionary<string,string>> snapshots = new Dictionary<int, Dictionary<string,string>>();
        private readonly SortedDictionary<string,string> units = new SortedDictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        private string sourceRoot;

        private static string[] ScreenInfo(int page) { return Index[page - FirstScreen]; }
        private static string PageName(int page) { return page < FirstScreen ? Ledger.Pages[page] : ScreenInfo(page)[2]; }

        private void ResetScreens()
        {
            snapshots.Clear();
            closedTabs.Clear();
            unitHistory.Clear();
            units.Clear();
            units.Add("KG", "Kilogram"); units.Add("NOS", "Numbers"); units.Add("MTR", "Metre");
            SeedParts();
            customers.Clear();
            customers.Add(Customer.Sample("C001","Marina Fabrication","Chennai"));
            customers.Add(Customer.Sample("C002","Kaveri Motors","Coimbatore"));
            if (sourceRoot != null) return;
            foreach (string start in new[] { Environment.CurrentDirectory, AppDomain.CurrentDomain.BaseDirectory })
            {
                var dir = new DirectoryInfo(start);
                for (int i = 0; i < 7 && dir != null; i++, dir = dir.Parent)
                    foreach (string folder in new[] { dir.FullName, Path.Combine(dir.FullName, "ERP") })
                        if (File.Exists(Path.Combine(folder, "ISmart.csproj"))) { sourceRoot = folder; return; }
            }
        }

        private static readonly string[] ModuleIcons = {
            "\uE80F", "\uE789", "\uE7BF", "\uE8B7", "\uE90F", "\uE73E", "\uE716",
            "\uE8C7", "\uE8A5", "\uE90F", "\uE713", "\uE8EF", "\uE8F1", "\uE710",
            "\uE721", "\uE77B", "\uE9D5", "\uE8A1", "\uE9D2", "\uE9F9"
        };

        private void MakeNavigation(int width)
        {
            var list = Put(rail, new Panel { AutoScroll = true }, 0, 109, width, rail.Height - 185);
            list.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            var hints = new ToolTip();
            var symbols = new Font("Segoe MDL2 Assets", 16, FontStyle.Regular, GraphicsUnit.Pixel);
            list.Disposed += delegate { hints.Dispose(); symbols.Dispose(); };
            for (int i = 0; i <= Modules.Length; i++)
            {
                string name = i == 0 ? "Overview" : Modules[i - 1];
                int item = i;
                var b = ActionButton(list, collapsed ? "" : name,
                    6, i * 41, width - SystemInformation.VerticalScrollBarWidth - 13, 37,
                    delegate { if (item == 0) OpenPage(0); else Browse(name); });
                b.TextAlign = collapsed ? ContentAlignment.MiddleCenter : ContentAlignment.MiddleLeft;
                b.AccessibleName = name;
                hints.SetToolTip(b, name);
                b.Font = Face(13, true);
                if (!collapsed) b.Padding = new Padding(31, 0, 0, 0);
                b.Paint += delegate(object sender, PaintEventArgs e)
                {
                    TextRenderer.DrawText(e.Graphics, ModuleIcons[item], symbols,
                        new Rectangle(collapsed ? 0 : 3, 0, collapsed ? b.Width : 28, b.Height),
                        Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                };
                b.ForeColor = Color.White;
                b.FlatAppearance.MouseOverBackColor = RailHover;
                nav.Add(b);
            }
        }

        private ScreenBrowser browser;
        private readonly HashSet<int> favorites = new HashSet<int>();
        private readonly List<int> closedTabs = new List<int>();
        private readonly Stack<KeyValuePair<string,string>> unitHistory = new Stack<KeyValuePair<string,string>>();

        private static string SearchText(string[] info)
        {
            string title = info[2].ToUpperInvariant();
            string text = String.Join(" ", info);
            if (IsCustomer(info)) text += " customer master marketing sales";
            if (info[4] == "20") text += " item master part master";
            if (title == "UOM") text += " unit of measure measurement units";
            if (title.Contains("GRN")) text += " goods receipt note goods received note";
            if (title.Contains("PURCHASE ORDER")) text += " PO";
            if (title.Contains("IN / OUT") || title.Contains("IN OUT")) text += " attendance punches inout";
            if (title.Contains("BILL OF MATERIAL")) text += " BOM";
            if (title.Contains("INVOICE")) text += " billing";
            return text;
        }

        private static int RememberClosed(List<int> history, int page)
        {
            history.Remove(page);
            history.Insert(0, page);
            if (history.Count <= 10) return -1;
            int oldest = history[10];
            history.RemoveAt(10);
            return oldest;
        }

        private static void RestoreUnit(IDictionary<string,string> target, KeyValuePair<string,string> change)
        {
            if (change.Value == null) target.Remove(change.Key);
            else target[change.Key] = change.Value;
        }

        internal static void TestWorkspace()
        {
            if (Index.Any(row => row.Length < 5)) throw new Exception("Incomplete catalog entry");
            if (Index.Count(IsCustomer) != 1) throw new Exception("Customer catalog entry");
            string[] item = Index.Single(row => row[4] == "20");
            if (item[2] != "Item Details" || !SearchText(item).Contains("item master")) throw new Exception("Item alias");
            string[] unit = Index.Single(row => row[4] == "5");
            if (!SearchText(unit).Contains("unit of measure")) throw new Exception("UOM alias");
            var history = new List<int>();
            for (int i = 1; i <= 10; i++) RememberClosed(history, i);
            if (RememberClosed(history, 11) != 1 || history.Count != 10 || history[0] != 11)
                throw new Exception("Tab history limit");
            RememberClosed(history, 5);
            if (history.Count != 10 || history[0] != 5) throw new Exception("Duplicate closed tab");
            var sample = new Dictionary<string,string>();
            RestoreUnit(sample, new KeyValuePair<string,string>("KG", "Kilogram"));
            if (sample["KG"] != "Kilogram") throw new Exception("Undo deletion");
            sample["KG"] = "Test";
            RestoreUnit(sample, new KeyValuePair<string,string>("KG", "Kilogram"));
            if (sample["KG"] != "Kilogram") throw new Exception("Undo edit");
            RestoreUnit(sample, new KeyValuePair<string,string>("KG", null));
            if (sample.ContainsKey("KG")) throw new Exception("Undo addition");
        }

        private void BrowseTabs()
        {
            Browse(null);
            browser.Restore("", 7);
        }

        private readonly List<int> recentScreens = new List<int>();

        private void Browse(string module)
        {
            DismissBrowser();
            foreach (var view in views.Values) view.Visible = false;
            browser = new ScreenBrowser(this, module);
            body.Controls.Add(browser);
            browser.BringToFront();
            browser.FocusSearch();
            for (int i = 0; i < nav.Count; i++)
                nav[i].BackColor = i > 0 && Modules[i - 1] == module ? Jade : Deep;
        }

        private void DismissBrowser()
        {
            if (browser == null) return;
            var old = browser;
            browser = null;
            old.Dispose();
        }

        private sealed class ScreenBrowser : Panel
        {
            private readonly Desk app;
            internal readonly string Module;
            private readonly TextBox query;
            private readonly Button clear, locate, back;
            private readonly List<Button> sections = new List<Button>();
            private readonly List<int> entries = new List<int>();
            private readonly List<int> results = new List<int>();
            private readonly Dictionary<int, string> searchIndex = new Dictionary<int, string>();
            private readonly Dictionary<int, string> alternatives = new Dictionary<int, string>();
            private readonly HashSet<int> available = new HashSet<int>();
            private readonly CardCanvas cards;
            private readonly Label heading, count, prompt;
            private readonly string[] categories = { "All", "Masters", "Transactions", "Reports", "Favorites", "Recent", "Samples", "Open", "Closed" };
            private static readonly string[] sampleModules = { "Dashboard", "Marketing", "Purchase", "Production", "Payroll" };
            private int group;
            private bool arranging;

            private string Area(int id) { return id < FirstScreen ? sampleModules[id] : ScreenInfo(id)[0]; }
            private string Kind(int id) { return id < FirstScreen ? "Samples" : ScreenInfo(id)[1]; }
            private string NameOf(int id)
            {
                if (id < FirstScreen) return id == 0 ? "Operations overview" : PageName(id) + " register";
                if (IsCustomer(ScreenInfo(id))) return "Customer Master";
                return alternatives.ContainsKey(id) ? alternatives[id] : PageName(id);
            }
            private string Keywords(int id)
            {
                return id < FirstScreen ? Area(id) + " " + PageName(id) + " sample register" : SearchText(ScreenInfo(id));
            }

            internal ScreenBrowser(Desk owner, string module)
            {
                app = owner; Module = module;
                DoubleBuffered = true;
                BackColor = app.Paper;
                Size = owner.body.ClientSize;
                Dock = DockStyle.Fill;
                heading = Caption(this, module ?? "All screens", 18, 25, 260, 38, 25, Color.White, true);
                heading.BackColor = Color.Transparent;
                count = Caption(this, "", 0, 0, 240, 26, 13, app.Muted, true);
                query = Put(this, new TextBox { BorderStyle = BorderStyle.None, Font = Face(16),
                    BackColor = app.Surface, ForeColor = app.Ink, AccessibleName = "Search screens by name or form" }, 0, 0, 180, 26);
                prompt = Caption(this, module == null ? "Search screens, modules or forms…" : "Search " + module + "…", 0, 0, 100, 22, 14, app.Muted);
                prompt.BackColor = app.Surface;
                prompt.Cursor = Cursors.IBeam;
                prompt.Click += delegate { query.Focus(); };
                prompt.BringToFront();
                clear = owner.ActionButton(this, "×", 0, 0, 30, 30, query.Clear);
                clear.AccessibleName = "Clear search";
                clear.Font = Face(20);
                locate = owner.ActionButton(this, "Locate ERP source", 0, 0, 160, 30, Locate);
                locate.ForeColor = app.Accent;
                back = owner.ActionButton(this, "×", 0, 0, 32, 32, () => app.OpenPage(app.active));
                back.AccessibleName = "Return to current tab";
                back.Font = Face(20); back.BackColor = app.Deep;
                back.ForeColor = Color.White; back.FlatAppearance.MouseOverBackColor = app.Jade;
                for (int i = 0; i < categories.Length; i++)
                {
                    int target = i;
                    var b = owner.ActionButton(this, categories[i], 0, 0, 80, 36,
                        delegate { group = target; RefreshResults(); query.Focus(); });
                    b.Font = Face(12, true);
                    sections.Add(b);
                }
                cards = new CardCanvas(this);
                Controls.Add(cards);
                for (int i = FirstScreen; i < FirstScreen + Index.Length; i++)
                    if (module == null || Area(i) == module || (module == "Marketing" && IsCustomer(ScreenInfo(i)))) entries.Add(i);
                for (int i = 0; i < FirstScreen; i++)
                    if (module == null || Area(i) == module) entries.Add(i);
                foreach (var matches in entries.Where(id => id >= FirstScreen)
                    .GroupBy(id => Area(id) + "|" + Kind(id) + "|" + PageName(id)).Where(g => g.Count() > 1))
                    foreach (var id in matches)
                    {
                        string file = Path.GetFileNameWithoutExtension(Path.GetFileNameWithoutExtension(ScreenInfo(id)[3]));
                        string label = Regex.Replace(Regex.Replace(file, "^frm", "", RegexOptions.IgnoreCase), "([a-z])([A-Z])", "$1 $2");
                        alternatives[id] = label.StartsWith(PageName(id), StringComparison.OrdinalIgnoreCase) ?
                            label : PageName(id) + " · " + label;
                    }
                foreach (int id in entries) searchIndex[id] = Keywords(id) + " " + NameOf(id);
                CheckLayouts();
                query.TextChanged += delegate { RefreshResults(); };
                query.GotFocus += delegate { Invalidate(); };
                query.LostFocus += delegate { Invalidate(); };
                Resize += delegate { ArrangeBrowser(); };
                ArrangeBrowser();
                RefreshResults();
            }

            protected override void OnMouseWheel(MouseEventArgs e)
            {
                cards.ScrollBy(-Math.Sign(e.Delta) * 108);
            }

            internal void FocusSearch() { query.Focus(); query.SelectAll(); }
            internal string FilterText { get { return query.Text; } }
            internal int Category { get { return group; } }
            internal void Restore(string filter, int category)
            {
                group = category;
                query.Text = filter;
                RefreshResults();
            }

            private void CheckLayouts()
            {
                available.Clear();
                foreach (int id in entries)
                    if (app.tabs.Contains(id) || id < FirstScreen || IsCustomer(ScreenInfo(id)) || ScreenInfo(id)[4] != "0" ||
                        (app.sourceRoot != null && File.Exists(Path.Combine(app.sourceRoot, ScreenInfo(id)[3]))))
                        available.Add(id);
            }

            private void Locate()
            {
                using (var pick = new OpenFileDialog { Filter = "ISmart project|ISmart.csproj", Title = "Select ISmart.csproj from the original ERP" })
                {
                    if (pick.ShowDialog(app) != DialogResult.OK) return;
                    app.sourceRoot = Path.GetDirectoryName(pick.FileName);
                    CheckLayouts();
                    RefreshResults();
                }
            }

            private void ArrangeBrowser()
            {
                if (arranging || Width < 100) return;
                arranging = true;
                int w = ClientSize.Width;
                int searchWidth = Math.Min(435, w * 48 / 100);
                int left = w - searchWidth - 70;
                heading.SetBounds(22, 29, Math.Max(1, left - 26), 42);
                query.SetBounds(left + 40, 34, Math.Max(1, searchWidth - 80), 25);
                prompt.SetBounds(query.Left + 3, query.Top, Math.Max(20, query.Width - 4), 22);
                clear.SetBounds(left + searchWidth - 36, 29, 29, 32);
                back.SetBounds(w - 52, 28, 34, 34);
                int[] weights = { 48, 78, 113, 76, 86, 69, 79, 63, 72 };
                int total = weights.Sum();
                int x = 0;
                for (int i = 0; i < sections.Count; i++)
                {
                    int part = w >= total ? weights[i] : weights[i] * w / total;
                    sections[i].SetBounds(x, 102, Math.Max(1, part - 2), 36);
                    x += part;
                }
                count.SetBounds(3, 145, Math.Max(1, w - 178), 33);
                locate.SetBounds(w - 164, 145, 163, 32);
                cards.SetBounds(0, 186, w, Math.Max(1, Height - 186));
                cards.MeasureCards(false);
                Invalidate();
                arranging = false;
            }

            private void RefreshResults()
            {
                var terms = query.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                string phrase = query.Text.Trim();
                var filtered = entries.Where(id => terms.All(word =>
                    searchIndex[id].IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0));
                if (group == 4) filtered = filtered.Where(id => app.favorites.Contains(id));
                else if (group == 5) filtered = filtered.Where(id => app.recentScreens.Contains(id));
                else if (group == 7) filtered = filtered.Where(id => app.tabs.Contains(id));
                else if (group == 8) filtered = filtered.Where(id => app.closedTabs.Contains(id));
                else if (group != 0) filtered = filtered.Where(id => Kind(id) == categories[group]);
                results.Clear();
                if (group == 5) results.AddRange(filtered.OrderBy(id => app.recentScreens.IndexOf(id)));
                else if (group == 7) results.AddRange(filtered.OrderBy(id => app.tabs.IndexOf(id)));
                else if (group == 8) results.AddRange(filtered.OrderBy(id => app.closedTabs.IndexOf(id)));
                else results.AddRange(filtered.OrderByDescending(id => String.Equals(NameOf(id), phrase, StringComparison.OrdinalIgnoreCase)
                    || (id >= FirstScreen && ScreenInfo(id)[4] == "20" &&
                        (String.Equals(phrase, "Item Master", StringComparison.OrdinalIgnoreCase) ||
                         String.Equals(phrase, "Part Master", StringComparison.OrdinalIgnoreCase))))
                    .ThenByDescending(id => terms.Length > 0 &&
                    NameOf(id).StartsWith(phrase, StringComparison.OrdinalIgnoreCase))
                    .ThenByDescending(id => app.favorites.Contains(id))
                    .ThenByDescending(id => available.Contains(id))
                    .ThenBy(id => id < FirstScreen ? 2 : ScreenInfo(id)[4] != "0" ? 0 : 1).ThenBy(id => NameOf(id)));
                clear.Visible = query.TextLength > 0;
                prompt.Visible = !clear.Visible;
                for (int i = 0; i < sections.Count; i++)
                {
                    var b = sections[i];
                    b.BackColor = i == group ? app.Jade : app.Surface;
                    b.ForeColor = i == group ? Color.White : app.Muted;
                    b.FlatAppearance.MouseOverBackColor = i == group ? ControlPaint.Dark(app.Jade, .15f) : app.Hover;
                }
                int missing = results.Count(id => !available.Contains(id));
                count.Text = group == 7 ? results.Count + " open   ·   Select a tab to switch" :
                    group == 8 ? results.Count + " closed   ·   Ctrl+Shift+T reopens the latest tab" :
                    results.Count + (results.Count == 1 ? " screen" : " screens") +
                    (missing > 0 ? "    ·    " + missing + " need ERP source" : "    ·    Select a star to pin a screen");
                cards.MeasureCards(true);
                Invalidate();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                if (app == null || query == null || Width < 20) return;
                var g = e.Graphics;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                var banner = new Rectangle(0, 0, Width - 1, 89);
                using (var path = Round(banner, 14))
                using (var fill = new System.Drawing.Drawing2D.LinearGradientBrush(banner, app.Deep, app.Jade, 15f))
                {
                    g.FillPath(fill, path);
                    var state = g.Save();
                    g.SetClip(path);
                    using (var pen = new Pen(Color.FromArgb(32, app.Highlight), 1))
                        for (int i = 0; i < 12; i++) g.DrawEllipse(pen, Width / 3 - 55 + i * 9, 7 + i * 3, 220, 154);
                    g.Restore(state);
                }
                using (var font = Face(11, true))
                    TextRenderer.DrawText(g, "ISmart    /    SCREEN DIRECTORY", font, new Point(21, 14), app.Highlight);
                var rect = new Rectangle(query.Left - 40, 22, query.Width + 80, 46);
                using (var shape = Round(rect, 10))
                using (var brush = new SolidBrush(app.Surface))
                using (var edge = new Pen(query.Focused ? app.Highlight : app.Surface, 2))
                using (var pen = new Pen(app.Muted, 2))
                {
                    g.FillPath(brush, shape);
                    if (query.Focused)
                    {
                        using (var ring = new Pen(app.Highlight, 5)) g.DrawPath(ring, shape);
                        edge.Color = app.Accent;
                    }
                    g.DrawPath(edge, shape);
                    g.DrawEllipse(pen, rect.X + 14, 37, 12, 12);
                    g.DrawLine(pen, rect.X + 25, 48, rect.X + 31, 54);
                }
            }

            internal static System.Drawing.Drawing2D.GraphicsPath Round(Rectangle r, int radius)
            {
                var p = new System.Drawing.Drawing2D.GraphicsPath();
                int d = radius * 2;
                p.AddArc(r.Left, r.Top, d, d, 180, 90);
                p.AddArc(r.Right - d, r.Top, d, d, 270, 90);
                p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
                p.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
                p.CloseFigure();
                return p;
            }

            protected override bool ProcessCmdKey(ref Message msg, Keys key)
            {
                if (key == Keys.Escape)
                {
                    if (query.TextLength > 0) query.Clear(); else app.OpenPage(app.active);
                    return true;
                }
                if (key == Keys.Enter && (query.Focused || cards.Focused)) { cards.OpenSelected(); return true; }
                if (key == (Keys.Control | Keys.D)) { cards.PinSelected(); return true; }
                if (key == Keys.Down || key == Keys.Up || key == Keys.PageDown || key == Keys.PageUp ||
                    (cards.Focused && (key == Keys.Left || key == Keys.Right)))
                {
                    cards.MoveSelection(key); return true;
                }
                return base.ProcessCmdKey(ref msg, key);
            }

            private sealed class CardCanvas : Panel
            {
                private readonly ScreenBrowser host;
                private readonly VScrollBar bar = new VScrollBar();
                private readonly ToolTip hint = new ToolTip();
                private readonly Font nameFont = Face(15, true), metaFont = Face(12, true);
                private readonly Font starFont = new Font("Segoe UI Symbol", 20, FontStyle.Regular, GraphicsUnit.Pixel);
                private int columns = 1, cellWidth = 270, selection, hot = -1;
                private const int Step = 108;

                internal CardCanvas(ScreenBrowser parent)
                {
                    host = parent;
                    SetStyle(ControlStyles.Selectable | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint |
                        ControlStyles.AllPaintingInWmPaint, true);
                    TabStop = true;
                    AccessibleName = "Screen results. Arrows to select, Enter to open, Ctrl+D to favorite.";
                    BackColor = host.app.Paper;
                    bar.Dock = DockStyle.Right;
                    bar.SmallChange = Step / 2;
                    bar.ValueChanged += delegate { hot = -1; Invalidate(); };
                    Controls.Add(bar);
                }

                private int Limit { get { return Math.Max(0, bar.Maximum - bar.LargeChange + 1); } }

                internal void MeasureCards(bool reset)
                {
                    int w = Math.Max(1, ClientSize.Width - SystemInformation.VerticalScrollBarWidth);
                    columns = Math.Max(1, Math.Min(4, w / 285));
                    cellWidth = Math.Max(1, w / columns);
                    int extent = (host.results.Count + columns - 1) / columns * Step;
                    bar.LargeChange = Math.Max(1, Height);
                    bar.Maximum = Math.Max(0, extent - 1);
                    bar.Visible = extent > Height;
                    bar.Value = reset ? 0 : Math.Min(bar.Value, Limit);
                    if (reset) selection = 0;
                    hot = -1;
                    Invalidate();
                }

                private Rectangle BoundsAt(int i)
                {
                    return new Rectangle((i % columns) * cellWidth + 2, (i / columns) * Step - bar.Value + 2, cellWidth - 12, Step - 12);
                }

                private int Hit(Point p)
                {
                    if (p.X < 0 || p.X >= cellWidth * columns || p.Y < 0) return -1;
                    int index = (p.Y + bar.Value) / Step * columns + p.X / cellWidth;
                    return index < host.results.Count && BoundsAt(index).Contains(p) ? index : -1;
                }

                protected override void OnMouseMove(MouseEventArgs e)
                {
                    base.OnMouseMove(e);
                    int index = Hit(e.Location);
                    if (index == hot) return;
                    hot = index;
                    Cursor = hot >= 0 ? Cursors.Hand : Cursors.Default;
                    if (hot < 0) hint.SetToolTip(this, "");
                    else
                    {
                        int id = host.results[hot];
                        hint.SetToolTip(this, host.NameOf(id) + (id < FirstScreen ? "" : Environment.NewLine + ScreenInfo(id)[3]));
                    }
                    Invalidate();
                }

                protected override void OnMouseLeave(EventArgs e)
                {
                    base.OnMouseLeave(e); hot = -1; Invalidate();
                }

                protected override void OnMouseWheel(MouseEventArgs e)
                {
                    ScrollBy(-Math.Sign(e.Delta) * Step);
                    var handled = e as HandledMouseEventArgs;
                    if (handled != null) handled.Handled = true;
                }

                internal void ScrollBy(int pixels)
                {
                    bar.Value = Math.Max(0, Math.Min(Limit, bar.Value + pixels));
                }

                protected override void OnMouseDown(MouseEventArgs e)
                {
                    base.OnMouseDown(e);
                    if (e.Button != MouseButtons.Left) return;
                    int i = Hit(e.Location);
                    if (i < 0) return;
                    Focus(); selection = i;
                    var r = BoundsAt(i);
                    if (e.X > r.Right - 45 && e.Y < r.Top + 46) PinSelected();
                    else OpenSelected();
                }

                internal void PinSelected()
                {
                    if (selection < 0 || selection >= host.results.Count) return;
                    int id = host.results[selection];
                    if (!host.app.favorites.Add(id)) host.app.favorites.Remove(id);
                    host.RefreshResults();
                }

                internal void OpenSelected()
                {
                    if (selection < 0 || selection >= host.results.Count) return;
                    int id = host.results[selection];
                    if (!host.app.tabs.Contains(id) && !host.available.Contains(id)) { host.Locate(); return; }
                    host.app.OpenPage(id);
                }

                internal void MoveSelection(Keys key)
                {
                    if (host.results.Count == 0) return;
                    int shift = key == Keys.Left ? -1 : key == Keys.Right ? 1 : key == Keys.Down ? columns :
                        key == Keys.Up ? -columns : (key == Keys.PageUp ? -1 : 1) * Math.Max(1, Height / Step) * columns;
                    selection = Math.Max(0, Math.Min(host.results.Count - 1, selection + shift));
                    var r = BoundsAt(selection);
                    if (r.Top < 0) ScrollBy(r.Top - 2);
                    else if (r.Bottom > Height) ScrollBy(r.Bottom - Height + 2);
                    Focus(); Invalidate();
                }

                protected override void OnPaint(PaintEventArgs e)
                {
                    base.OnPaint(e);
                    if (cellWidth < 120 || host == null) return;
                    var g = e.Graphics;
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    if (host.results.Count == 0)
                    {
                        string message = host.query.TextLength > 0 ? "No matches. Clear the search or choose All." :
                            host.group == 8 ? "Your last 10 closed tabs will appear here until sign-out." :
                            host.group == 4 ? "Star a screen to add it to Favorites." :
                            host.group == 5 ? "Screens you open will appear here." : "No matching screens. Try All or clear your search.";
                        TextRenderer.DrawText(g, message, nameFont, ClientRectangle, host.app.Muted,
                            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
                        return;
                    }
                    int start = bar.Value / Step * columns;
                    int end = Math.Min(host.results.Count, start + (Height / Step + 2) * columns);
                    for (int i = start; i < end; i++) DrawCard(g, i);
                }

                private void DrawCard(Graphics g, int i)
                {
                    var app = host.app;
                    int id = host.results[i];
                    string type = host.Kind(id);
                    bool favorite = app.favorites.Contains(id), selected = i == (hot >= 0 ? hot : selection);
                    var r = BoundsAt(i);
                    Color color = app.Accent;
                    using (var shape = Round(r, 11))
                    using (var bg = new SolidBrush(i == hot ? app.Hover : app.Surface))
                    using (var edge = new Pen(selected ? app.Accent : app.dark ? Color.FromArgb(50, 72, 96) : Color.FromArgb(216, 226, 235), selected ? 2f : 1f))
                    {
                        g.FillPath(bg, shape); g.DrawPath(edge, shape);
                    }
                    int x = r.X + 14, y = r.Y + 13;
                    using (var badge = Round(new Rectangle(x, y, 32, 32), 9))
                    using (var soft = new SolidBrush(Color.FromArgb(32, color)))
                    using (var pen = new Pen(color, 1.8f))
                    {
                        g.FillPath(soft, badge);
                        if (type == "Masters")
                        {
                            for (int a = 0; a < 4; a++) g.DrawRectangle(pen, x + 8 + 10 * (a % 2), y + 8 + 10 * (a / 2), 6, 6);
                        }
                        else if (type == "Reports")
                        {
                            g.DrawLine(pen, x + 9, y + 23, x + 9, y + 16);
                            g.DrawLine(pen, x + 16, y + 23, x + 16, y + 8);
                            g.DrawLine(pen, x + 23, y + 23, x + 23, y + 12);
                        }
                        else
                        {
                            g.DrawLines(pen, new[] { new Point(x + 7, y + 11), new Point(x + 24, y + 11), new Point(x + 19, y + 6) });
                            g.DrawLines(pen, new[] { new Point(x + 25, y + 21), new Point(x + 8, y + 21), new Point(x + 13, y + 26) });
                        }
                    }
                    var flags = TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine;
                    string kind = host.Module == null ? host.Area(id) + "  /  " + type : type;
                    if (app.tabs.Contains(id)) kind = (id == app.active ? "Current" : "Open") + "  ·  " + kind;
                    TextRenderer.DrawText(g, kind, metaFont, new Rectangle(x + 41, y, r.Width - 105, 32), color, flags);
                    TextRenderer.DrawText(g, favorite ? "★" : "☆", starFont, new Rectangle(r.Right - 38, y - 3, 34, 34),
                        favorite ? Color.FromArgb(224, 152, 19) : app.Muted, flags);
                    TextRenderer.DrawText(g, host.NameOf(id), nameFont, new Rectangle(x - 2, y + 34, r.Width - 52, 44),
                        app.Ink, TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.VerticalCenter);
                    TextRenderer.DrawText(g, host.available.Contains(id) ? "›" : "+", starFont,
                        new Rectangle(r.Right - 32, y + 34, 26, 40), app.Accent, flags);
                }

                protected override void Dispose(bool disposing)
                {
                    if (disposing) { nameFont.Dispose(); metaFont.Dispose(); starFont.Dispose(); hint.Dispose(); }
                    base.Dispose(disposing);
                }
            }
        }

        // Read plain text C1 schema values only. No resource object deserialization.
        private static void ReadFlexHeaders(string path, Dictionary<string,string[]> fields)
        {
            string resources = Regex.Replace(path, @"\.designer\.cs$", ".resx", RegexOptions.IgnoreCase);
            if (!File.Exists(resources) || resources == path || !fields.Values.Any(f => f[0] == "C1FlexGrid")) return;
            try
            {
                var options = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null };
                using (var reader = System.Xml.XmlReader.Create(resources, options))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType != System.Xml.XmlNodeType.Element || reader.Name != "data") continue;
                        string key = reader.GetAttribute("name") ?? "";
                        if (!key.EndsWith(".ColumnInfo", StringComparison.Ordinal)) continue;
                        string[] field;
                        if (!fields.TryGetValue(key.Substring(0, key.Length - 11), out field) || field[0] != "C1FlexGrid") continue;
                        if (!reader.ReadToDescendant("value")) continue;
                        string schema = reader.ReadElementContentAsString();
                        var labels = new List<string>();
                        foreach (Match m in Regex.Matches(schema, @"\d+\{([^{}]+)\}"))
                        {
                            string spec = m.Groups[1].Value;
                            if (spec.Contains("Visible:False;") || spec.Contains("Width:0;")) continue;
                            var name = Regex.Match(spec, "Caption:\"([^\"]+)\"");
                            if (!name.Success) name = Regex.Match(spec, "Name:\"([^\"]+)\"");
                            if (name.Success) labels.Add(name.Groups[1].Value.Replace('|', '/').Replace('~', ' '));
                        }
                        field[9] = String.Join("~", labels);
                    }
                }
            }
            catch (System.Xml.XmlException) { }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        // Read only designer declarations. Never compile, load or execute the legacy source.
        private static string[] ReadDesigner(string path)
        {
            string source = File.ReadAllText(path);
            var fields = new Dictionary<string,string[]>();
            var children = new Dictionary<string,List<string>>();
            var headers = new Dictionary<string,string>();
            foreach (Match m in Regex.Matches(source, @"this\.(\w+) = new ([\w.]+)\(\);"))
            {
                string id = m.Groups[1].Value;
                fields[id] = new[] { m.Groups[2].Value.Split('.').Last(), id, "", "0", "0", "100", "23", "", "", "" };
            }
            foreach (Match m in Regex.Matches(source, @"this\.(\w+)\.(Location|Size|Text|Visible|ReadOnly|Enabled|Checked|HeaderText|ForeColor|Font|Multiline) = ([^\r\n]*);"))
            {
                string id = m.Groups[1].Value, prop = m.Groups[2].Value, v = m.Groups[3].Value;
                string[] item;
                if (!fields.TryGetValue(id, out item)) continue;
                if (prop == "Location" || prop == "Size")
                {
                    var nums = Regex.Matches(v, @"-?\d+");
                    int offset = prop == "Location" ? 3 : 5;
                    if (nums.Count == 2) { item[offset] = nums[0].Value; item[offset + 1] = nums[1].Value; }
                }
                else if ((prop == "Text" || prop == "HeaderText") && v.StartsWith("\"") && v.EndsWith("\"") && v.Length >= 2)
                {
                    string label = v.Substring(1, v.Length - 2).Replace('|', '/').Replace("\\r\\n", " ").Replace("\\\"", "\"");
                    if (prop == "HeaderText") headers[id] = label.Replace('~', ' ');
                    else if (!item[0].Contains("TextBox") || Regex.IsMatch(label, @"^[0-9.,]*$")) item[7] = label;
                }
                else if (prop == "Visible" && v == "false") item[8] += "H";
                else if (prop == "Enabled" && v == "false") item[8] += "D";
                else if (prop == "ReadOnly" && v == "true") item[8] += "R";
                else if (prop == "Checked" && v == "true") item[8] += "C";
                else if (prop == "ForeColor" && v.Contains("Red")) item[8] += "X";
                else if (prop == "Font" && v.Contains("Bold")) item[8] += "B";
                else if (prop == "Multiline" && v == "true") item[8] += "M";
            }
            foreach (Match m in Regex.Matches(source, @"this\.(\w+)\.Columns\.AddRange\(new [^{;]+\{([^}]+)\}\);"))
            {
                string[] grid;
                if (!fields.TryGetValue(m.Groups[1].Value, out grid)) continue;
                var captions = new List<string>();
                foreach (Match col in Regex.Matches(m.Groups[2].Value, @"this\.(\w+)"))
                {
                    string key = col.Groups[1].Value;
                    if (headers.ContainsKey(key) && !fields[key][8].Contains("H")) captions.Add(headers[key]);
                }
                grid[9] = String.Join("~", captions);
            }
            foreach (Match m in Regex.Matches(source, @"this\.(?:(\w+)\.)?Controls\.Add\(this\.(\w+)\);"))
            {
                string parent = m.Groups[1].Success ? m.Groups[1].Value : "root";
                if (!children.ContainsKey(parent)) children[parent] = new List<string>();
                children[parent].Add(m.Groups[2].Value);
            }
            ReadFlexHeaders(path, fields);
            var queue = new Queue<string>();
            var output = new List<string>();
            queue.Enqueue("root");
            while (queue.Count != 0)
            {
                string parent = queue.Dequeue();
                if (!children.ContainsKey(parent)) continue;
                foreach (string id in children[parent])
                {
                    string[] row;
                    if (!fields.TryGetValue(id, out row) || row[8].Contains("H") || row[2] != "") continue;
                    row[2] = parent;
                    output.Add(String.Join("|", row));
                    queue.Enqueue(id);
                }
            }
            return output.ToArray();
        }

        private static IEnumerable<Control> Fields(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                if (c is TextBox || c is ComboBox || c is CheckBox || c is RadioButton || c is DateTimePicker || c is TabControl) yield return c;
                if (c is Panel || c is TabControl || c is GroupBox)
                    foreach (var nested in Fields(c)) yield return nested;
            }
        }

        private void RememberFields(int onlyPage = -1)
        {
            foreach (var view in views.Where(v => v.Key >= FirstScreen && (onlyPage < 0 || v.Key == onlyPage)))
            {
                var customerPage = view.Value.Controls.OfType<CustomerPage>().FirstOrDefault();
                if (customerPage != null) { snapshots[view.Key] = customerPage.Draft(); continue; }
                var itemPage = view.Value.Controls.OfType<ItemPage>().FirstOrDefault();
                if (itemPage != null) { snapshots[view.Key] = itemPage.Draft(); continue; }
                var master = view.Value.Controls.OfType<UnitMaster>().FirstOrDefault();
                if (master != null) { snapshots[view.Key] = master.Draft(); continue; }
                var values = new Dictionary<string,string>();
                foreach (Control c in Fields(view.Value))
                {
                    if (c.Name.Length == 0) continue;
                    values[c.Name] = c is CheckBox ? ((CheckBox)c).Checked.ToString() :
                        c is RadioButton ? ((RadioButton)c).Checked.ToString() :
                        c is TabControl ? ((TabControl)c).SelectedIndex.ToString() : c.Text;
                }
                snapshots[view.Key] = values;
            }
        }

        private void MakeScreen(Panel parent, int page, bool original = false)
        {
            string[] info = ScreenInfo(page);
            int fallback = Int32.Parse(info[4]);
            if (IsCustomer(info) && !original)
            {
                Dictionary<string,string> saved;
                snapshots.TryGetValue(page,out saved);
                parent.Controls.Add(new CustomerPage(this,saved));
                return;
            }
            if (fallback == 20 && !original)
            {
                Dictionary<string,string> saved;
                snapshots.TryGetValue(page, out saved);
                parent.Controls.Add(new ItemPage(this, page, saved));
                return;
            }
            if (fallback == 5)
            {
                Dictionary<string,string> draft;
                snapshots.TryGetValue(page, out draft);
                parent.Controls.Add(new UnitMaster(this, draft));
                return;
            }
            string[] rows = null;
            string path = sourceRoot == null ? null : Path.Combine(sourceRoot, info[3]);
            if (File.Exists(path))
            {
                try { rows = ReadDesigner(path); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
            if ((rows == null || rows.Length == 0) && fallback > 0) rows = ErpCatalog.Layout(fallback);
            int width = Math.Max(560, body.Width - 24);
            Caption(parent, info[0] + "   /   " + info[2], 0, 0, width - 178, 38, 20, Ink, true);
            if (!original) ActionButton(parent, "Other screens", width - 155, 0, 155, 35, () => Browse(info[0]));
            string note = "Layout preview   /   Draft fields only. Database, posting and printing actions are disabled.";
            Caption(parent, note, 0, 40, width, 32, 13, Muted);
            if (rows == null || rows.Length == 0)
            {
                Caption(parent, "Layout unavailable. Use Locate ERP source and select ISmart.csproj, then close and reopen this tab.",
                    0, 95, width, 70, 15, Ink);
                Caption(parent, info[3], 0, 166, width, 45, 13, Muted);
                return;
            }
            var canvas = Put(parent, new Panel { BackColor = Surface }, 0, 78, width, 100);
            canvas.SuspendLayout();
            var controls = new Dictionary<string,Control> { { "root", canvas } };
            int right = width, bottom = 100;
            foreach (string line in rows)
            {
                var f = line.Split('|');
                Control container;
                if (f.Length != 10 || !controls.TryGetValue(f[2], out container)) continue;
                int x = Math.Max(0, Int32.Parse(f[3])), y = Math.Max(0, Int32.Parse(f[4]));
                int w = Int32.Parse(f[5]), h = Int32.Parse(f[6]);
                if (w <= 0 || h <= 0 || w > 6000 || h > 6000 || x > 6000 || y > 6000) continue;
                string text = f[7], flags = f[8];
                Control c;
                switch (f[0])
                {
                    case "Label": case "LinkLabel":
                        c = new Label { TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
                        w += 5; h = Math.Max(h, 17); break;
                    case "GroupBox": c = new GroupBox(); break;
                    case "Panel": c = new Panel(); break;
                    case "TabControl": c = new TabControl(); break;
                    case "TabPage": c = new TabPage { AutoScroll = true, UseVisualStyleBackColor = false }; break;
                    case "TextBox": case "MaskedTextBox": case "RichTextBox":
                        c = new TextBox { ReadOnly = flags.Contains("R"), Multiline = flags.Contains("M") || f[0] == "RichTextBox" }; break;
                    case "ComboBox": c = new ComboBox(); break;
                    case "DateTimePicker": c = new DateTimePicker { Format = DateTimePickerFormat.Short }; break;
                    case "CheckBox": c = new CheckBox { Checked = flags.Contains("C") }; break;
                    case "RadioButton": c = new RadioButton { Checked = flags.Contains("C") }; break;
                    case "Button":
                        var button = new Button { FlatStyle = FlatStyle.Flat };
                        button.FlatAppearance.BorderSize = 0;
                        button.Enabled = false;
                        c = button;
                        break;
                    case "DataGridViewEx": case "DataGridView": case "C1FlexGrid":
                        var table = new DataGridView { AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                            RowHeadersVisible = false, ReadOnly = true, BackgroundColor = Surface, BorderStyle = BorderStyle.FixedSingle,
                            EnableHeadersVisualStyles = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect };
                        table.ColumnHeadersDefaultCellStyle.BackColor = table.ColumnHeadersDefaultCellStyle.SelectionBackColor = Deep;
                        table.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
                        table.DefaultCellStyle.BackColor = Surface; table.DefaultCellStyle.ForeColor = Ink;
                        table.DefaultCellStyle.SelectionBackColor = Jade; table.DefaultCellStyle.SelectionForeColor = Color.White;
                        foreach (string header in f[9].Split(new[] { '~' }, StringSplitOptions.RemoveEmptyEntries))
                            table.Columns.Add("c" + table.Columns.Count, header);
                        if (table.Columns.Count == 0)
                        {
                            table.Columns.Add("preview", "Grid columns require ERP data");
                            table.Columns[0].Width = 270;
                        }
                        c = table; break;
                    default: continue;
                }
                if ((container is TabControl) != (c is TabPage)) { c.Dispose(); continue; }
                c.Name = f[1];
                c.Font = Face(12, flags.Contains("B"));
                if (!(c is DateTimePicker || c is DataGridView || c is TabControl || c is Panel && !(c is TabPage))) c.Text = text;
                c.ForeColor = flags.Contains("X") || text.StartsWith("*") ? Color.IndianRed : Ink;
                c.BackColor = c is TextBox || c is ComboBox ? Paper : Surface;
                if (flags.Contains("D")) c.Enabled = false;
                if (c is Button) { c.BackColor = c.Enabled ? Jade : Paper; c.ForeColor = c.Enabled ? Color.White : Muted; }
                Put(container, c, x, y, w, h);
                controls[f[1]] = c;
                if (container == canvas) { right = Math.Max(right, x + w + 10); bottom = Math.Max(bottom, y + h + 10); }
            }
            canvas.Size = new Size(right, bottom);
            canvas.ResumeLayout(true);
            if (controls.Count == 1) Caption(canvas, "This form uses controls unavailable in the offline viewer.", 18, 12, width - 42, 58, 15, Muted);
            if (!original && snapshots.ContainsKey(page))
                foreach (var entry in snapshots[page])
                {
                    Control c;
                    if (!controls.TryGetValue(entry.Key, out c)) continue;
                    if (c is CheckBox) ((CheckBox)c).Checked = entry.Value == "True";
                    else if (c is RadioButton) ((RadioButton)c).Checked = entry.Value == "True";
                    else if (c is TabControl)
                    {
                        int index = Int32.Parse(entry.Value);
                        if (index >= 0 && index < ((TabControl)c).TabCount) ((TabControl)c).SelectedIndex = index;
                    }
                    else if (c is TextBox || c is ComboBox || c is DateTimePicker) c.Text = entry.Value;
                }
        }

        // UOM pilot. Keep this view independent of the legacy DLLs and database.
        private sealed class UnitMaster : Panel
        {
            private readonly Desk app;
            private readonly Panel editor, register;
            private readonly Label caption, message, total, foot;
            private readonly TextBox code, name, search;
            private readonly Panel codeBox, nameBox, searchBox;
            private readonly UnitButton submit, cancel, export, clear, more, filterColumn;
            private readonly DataGridView grid;
            private string editing;
            private bool changing;
            private int hoverRow = -1, hoverCol = -1;
            private readonly Color warning;

            internal UnitMaster(Desk owner, Dictionary<string, string> state)
            {
                app = owner;
                DoubleBuffered = true;
                BackColor = app.Paper;
                MinimumSize = new Size(590, 423);
                Dock = DockStyle.Fill;
                warning = app.dark ? Color.LightSalmon : Color.FromArgb(175, 46, 61);
                banner = new Banner(app);
                Controls.Add(banner);
                more = new UnitButton(app, banner, "Screens", "menu", false, delegate { app.Browse("Marketing"); });
                export = new UnitButton(app, banner, "Export", "export", false, OpenExport);
                motion.Tick += delegate { Animate(); };
                editor = new Sheet(app);
                register = new Sheet(app);
                Controls.AddRange(new Control[] { editor, register });
                undo = new UnitButton(app, editor, "Undo", "clear", false, UndoUnit);
                undo.AccessibleName = "Undo last unit change (Ctrl+Shift+Z)";
                caption = Caption(editor, "Add unit", 18, 8, 140, 26, 16, app.Ink, true);
                code = new TextBox { Name = "TxtUOMCode", MaxLength = 50, CharacterCasing = CharacterCasing.Upper, AccessibleName = "UOM code" };
                name = new TextBox { Name = "TxtUOMName", MaxLength = 150, AccessibleName = "UOM name" };
                search = new TextBox { Name = "TxtSUOMCode", AccessibleName = "Filter by UOM code or name" };
                codeBox = new EntryField(this, editor, code, false);
                nameBox = new EntryField(this, editor, name, false);
                submit = new UnitButton(app, editor, "Save", "save", true, SaveUnit);
                cancel = new UnitButton(app, editor, "Cancel", "cancel", false, delegate { if (CanDiscard()) { ResetEditor(); Notify("Ready to add a unit.", false); } });
                message = Caption(editor, "", 18, 106, 460, 22, 13, app.Muted);
                total = Caption(register, "", 18, 12, 175, 36, 16, app.Ink, true);
                searchBox = new EntryField(this, register, search, true);
                var hint = Caption(searchBox, "Search code or name", 35, 6, 160, 24, 13, app.Muted);
                hint.BackColor = app.Paper;
                hint.Cursor = Cursors.IBeam;
                hint.Click += delegate { search.Focus(); };
                hint.BringToFront();
                search.GotFocus += delegate { hint.Visible = false; };
                search.LostFocus += delegate { hint.Visible = search.TextLength == 0; };
                search.TextChanged += delegate { hint.Visible = search.TextLength == 0 && !search.Focused; };
                clear = new UnitButton(app, register, "Show all", "clear", false, ShowAll);
                filterColumn = new UnitButton(app, register, "Both", "filter", false, delegate
                {
                    scope = (scope + 1) % 3;
                    filterColumn.Text = scope == 0 ? "Both" : scope == 1 ? "Code" : "Name";
                    hint.Text = scope == 0 ? "Search code or name" : scope == 1 ? "Search UOM code" : "Search UOM name";
                    pageIndex = 0; Fill(); search.Focus();
                });
                filterColumn.AccessibleName = "Filter by both fields, code or name";
                previous = new UnitButton(app, register, "Prev", "prev", false, () => ChangePage(-1));
                next = new UnitButton(app, register, "Next", "next", false, () => ChangePage(1));
                pageNumber = Caption(register, "", 0, 0, 64, 29, 13, app.Ink, true);
                pageNumber.TextAlign = ContentAlignment.MiddleCenter;
                grid = new SmoothTable {
                    Name = "GrdUOM", AccessibleName = "Unit register", ReadOnly = true,
                    AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false,
                    MultiSelect = false, RowHeadersVisible = false, BorderStyle = BorderStyle.None,
                    BackgroundColor = app.Surface, GridColor = app.Paper, Font = Face(14),
                    CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                    SelectionMode = DataGridViewSelectionMode.FullRowSelect, EnableHeadersVisualStyles = false,
                    ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                    ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                    ColumnHeadersHeight = 35, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                };
                grid.RowTemplate.Height = 40;
                grid.ColumnHeadersDefaultCellStyle.BackColor = app.Deep;
                grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = app.Deep;
                grid.ColumnHeadersDefaultCellStyle.ForeColor = grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.White;
                grid.ColumnHeadersDefaultCellStyle.Font = Face(13, true);
                grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(9, 0, 0, 0);
                grid.DefaultCellStyle.Padding = new Padding(9, 0, 0, 0);
                grid.DefaultCellStyle.BackColor = app.Surface;
                grid.DefaultCellStyle.ForeColor = app.Ink;
                grid.AlternatingRowsDefaultCellStyle.BackColor = app.Paper;
                grid.DefaultCellStyle.SelectionBackColor = app.Hover;
                grid.DefaultCellStyle.SelectionForeColor = app.Ink;
                grid.Columns.Add("code", "UOM code");
                grid.Columns.Add("name", "UOM name");
                grid.Columns[0].FillWeight = 85;
                grid.Columns[1].FillWeight = 170;
                grid.Columns[0].DefaultCellStyle.Font = Face(14, true);
                foreach (string action in new[] { "Edit", "Delete" })
                {
                    var column = new DataGridViewButtonColumn { Name = action, HeaderText = action, Text = action,
                        UseColumnTextForButtonValue = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.None, Width = 100 };
                    grid.Columns.Add(column);
                }
                grid.Columns[0].SortMode = grid.Columns[1].SortMode = DataGridViewColumnSortMode.Programmatic;
                grid.ColumnHeaderMouseClick += delegate(object sender, DataGridViewCellMouseEventArgs e)
                {
                    if (e.ColumnIndex < 0 || e.ColumnIndex > 1 || e.Button != MouseButtons.Left) return;
                    reverse = sortedBy == e.ColumnIndex && !reverse;
                    sortedBy = e.ColumnIndex; pageIndex = 0; Fill();
                };
                grid.RowPrePaint += PaintRow;
                grid.CellPainting += PaintAction;
                grid.CellMouseEnter += delegate(object sender, DataGridViewCellEventArgs e)
                {
                    hoverRow = e.RowIndex; hoverCol = e.ColumnIndex;
                    if (hoverRow >= 0 && hoverRow < grid.Rows.Count) grid.InvalidateRow(hoverRow);
                    if (hoverRow >= 0 && hoverCol >= 2) { grid.Cursor = Cursors.Hand; grid.InvalidateCell(hoverCol, hoverRow); }
                };
                grid.CellMouseLeave += delegate
                {
                    int row = hoverRow;
                    hoverRow = hoverCol = -1; grid.Cursor = Cursors.Default;
                    if (row >= 0 && row < grid.RowCount) grid.InvalidateRow(row);
                };
                grid.CellContentClick += delegate(object sender, DataGridViewCellEventArgs e)
                {
                    if (e.RowIndex < 0 || e.ColumnIndex < 2) return;
                    string key = Convert.ToString(grid.Rows[e.RowIndex].Cells[0].Value);
                    if (e.ColumnIndex == 2) BeginEdit(key); else DeleteUnit(key);
                };
                grid.CellDoubleClick += delegate(object sender, DataGridViewCellEventArgs e)
                {
                    if (e.RowIndex >= 0 && e.ColumnIndex >= 0 && e.ColumnIndex < 2)
                        BeginEdit(Convert.ToString(grid.Rows[e.RowIndex].Cells[0].Value));
                };
                register.Controls.Add(grid);
                foot = Caption(register, "", 18, 0, 450, 29, 12, app.Muted);
                if (state != null)
                {
                    string value;
                    if (state.TryGetValue("scope", out value)) scope = Int32.Parse(value);
                    if (state.TryGetValue("page", out value)) pageIndex = Int32.Parse(value);
                    if (state.TryGetValue("sort", out value)) sortedBy = Int32.Parse(value);
                    reverse = state.TryGetValue("reverse", out value) && value == "True";
                    filterColumn.Text = scope == 0 ? "Both" : scope == 1 ? "Code" : "Name";
                    hint.Text = scope == 0 ? "Search code or name" : scope == 1 ? "Search UOM code" : "Search UOM name";
                    if (state.TryGetValue("editing", out value) && value != null && app.units.ContainsKey(value)) editing = value;
                    if (state.TryGetValue(code.Name, out value)) code.Text = value;
                    if (state.TryGetValue(name.Name, out value)) name.Text = value;
                    if (state.TryGetValue(search.Name, out value)) search.Text = value;
                }
                search.TextChanged += delegate { pageIndex = 0; Fill(); };
                code.KeyDown += delegate(object sender, KeyEventArgs e)
                {
                    if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; name.Focus(); }
                };
                name.KeyDown += delegate(object sender, KeyEventArgs e)
                {
                    if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SaveUnit(); }
                };
                Resize += delegate { ArrangeUnits(); };
                ArrangeUnits(); SetMode(); Fill();
            }

            internal Dictionary<string,string> Draft()
            {
                return new Dictionary<string,string> { { "scope", scope.ToString() }, { "page", pageIndex.ToString() },
                    { "sort", sortedBy.ToString() }, { "reverse", reverse.ToString() }, { "editing", editing }, { code.Name, code.Text },
                    { name.Name, name.Text }, { search.Name, search.Text } };
            }

            private sealed class Sheet : Panel
            {
                private readonly Desk app;
                internal Sheet(Desk owner)
                {
                    app = owner; BackColor = owner.Surface; DoubleBuffered = true;
                    ResizeRedraw = true;
                }
                protected override void OnPaint(PaintEventArgs e)
                {
                    base.OnPaint(e);
                    if (Width < 30 || Height < 30) return;
                    e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    e.Graphics.Clear(app.Paper);
                    using (var shape = ScreenBrowser.Round(new Rectangle(1, 1, Width - 3, Height - 3), 12))
                    using (var brush = new SolidBrush(app.Surface))
                    using (var edge = new Pen(app.dark ? Color.FromArgb(50, 72, 96) : Color.FromArgb(214, 225, 234)))
                    {
                        e.Graphics.FillPath(brush, shape); e.Graphics.DrawPath(edge, shape);
                    }
                }
            }

            private sealed class SmoothTable : DataGridView
            {
                internal SmoothTable() { DoubleBuffered = true; }
            }

            private void ArrangeUnits()
            {
                int w = ClientSize.Width;
                if (w < 590 || changing) return;
                changing = true;
                int h = Height < 525 ? 68 : 82;
                banner.SetBounds(0, 0, w, h);
                export.SetBounds(w - 249, (h - 38) / 2, 109, 38);
                more.SetBounds(w - 130, (h - 38) / 2, 112, 38);
                editor.SetBounds(0, h + 11, w, 126);
                int codeWidth = Math.Min(244, Math.Max(134, w / 5));
                int buttonX = w - 228;
                codeBox.SetBounds(16, 36, codeWidth, 55);
                nameBox.SetBounds(codeBox.Right + 8, 36, buttonX - codeBox.Right - 20, 55);
                submit.SetBounds(buttonX, 41, 101, 44); cancel.SetBounds(buttonX + 109, 41, 101, 44);
                undo.SetBounds(w - 109, 5, 91, 29);
                message.SetBounds(18, 94, w - 70, 23);
                register.SetBounds(0, editor.Bottom + 11, w, Height - editor.Bottom - 11);
                clear.SetBounds(w - 125, 12, 110, 38);
                int filterWidth = Math.Min(365, w - 384);
                searchBox.SetBounds(clear.Left - filterWidth - 7, 11, filterWidth, 41);
                filterColumn.SetBounds(searchBox.Left - 100, 12, 94, 38);
                total.Width = filterColumn.Left - 25;
                grid.SetBounds(14, 60, w - 28, Math.Max(78, register.Height - 109));
                int bottom = register.Height - 42;
                previous.SetBounds(w - 248, bottom, 80, 33);
                pageNumber.SetBounds(w - 168, bottom, 72, 33);
                next.SetBounds(w - 96, bottom, 80, 33);
                foot.SetBounds(18, bottom, w - (maxPage > 0 ? 270 : 36), 33);
                changing = false;
            }

            private readonly Banner banner;
            private readonly UnitButton previous, next, undo;
            private readonly Label pageNumber;
            private readonly Timer motion = new Timer { Interval = 16 };
            private readonly System.Diagnostics.Stopwatch clock = new System.Diagnostics.Stopwatch();
            private readonly List<KeyValuePair<string,string>> matches = new List<KeyValuePair<string,string>>();
            private const int PageSize = 10;
            private int pageIndex, sortedBy, scope;
            private bool reverse, invalid;
            private string savedCode;
            private int maxPage { get { return Math.Max(0, (matches.Count - 1) / PageSize); } }

            private static Color Mix(Color a, Color b, float ratio)
            {
                ratio = Math.Max(0f, Math.Min(1f, ratio));
                return Color.FromArgb((int)(a.R + (b.R - a.R) * ratio), (int)(a.G + (b.G - a.G) * ratio),
                    (int)(a.B + (b.B - a.B) * ratio));
            }

            private sealed class Banner : Panel
            {
                private readonly Desk app;
                internal Banner(Desk owner)
                {
                    app = owner;
                    DoubleBuffered = ResizeRedraw = true;
                    BackColor = app.Paper;
                }

                internal void PaintGradient(Graphics g)
                {
                    if (Width < 160 || Height < 2) return;
                    var rect = new Rectangle(0, 0, Width - 1, Height - 1);
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    using (var path = ScreenBrowser.Round(rect, 14))
                    using (var paint = new System.Drawing.Drawing2D.LinearGradientBrush(rect, app.Deep, app.Jade, 8f))
                    {
                        g.FillPath(paint, path);
                        var state = g.Save();
                        g.SetClip(path);
                        using (var pen = new Pen(Color.FromArgb(44, app.Highlight), 1.3f))
                        {
                            int center = Width * 55 / 100;
                            for (int i = 0; i < 15; i++)
                                g.DrawBezier(pen, center - 210, 112 + i * 3, center - 20, -60 + i * 6,
                                    center + 40, 135 - i * 7, center + 250, -65 + i * 5);
                        }
                        g.Restore(state);
                    }
                }

                protected override void OnPaint(PaintEventArgs e)
                {
                    if (Width < 160) return;
                    var g = e.Graphics;
                    PaintGradient(g);
                    int top = Height / 2 - 23;
                    using (var tile = ScreenBrowser.Round(new Rectangle(20, top, 46, 46), 13))
                    using (var soft = new SolidBrush(Color.FromArgb(35, app.Highlight)))
                    using (var pen = new Pen(app.Highlight, 1.8f))
                    {
                        g.FillPath(soft, tile);
                        var transform = g.Save();
                        g.TranslateTransform(43, top + 23); g.RotateTransform(-40);
                        g.DrawRectangle(pen, -14, -6, 28, 12);
                        for (int n = 0; n < 5; n++) g.DrawLine(pen, -10 + n * 5, -6, -10 + n * 5, n % 2 == 0 ? 0 : -3);
                        g.Restore(transform);
                    }
                    using (var small = Face(11, true))
                    using (var large = Face(24, true))
                    {
                        TextRenderer.DrawText(g, "MARKETING   /   MASTERS", small, new Point(81, top), app.Highlight);
                        TextRenderer.DrawText(g, "UOM Master", large, new Point(79, top + 14), Color.White);
                    }
                }
            }

            private sealed class EntryField : Panel
            {
                private readonly UnitMaster view;
                private readonly TextBox input;
                private readonly bool filter;
                private readonly string label;
                private readonly Label placeholder;
                private readonly Timer timer = new Timer { Interval = 15 };
                private readonly Font small = Face(12, true), large = Face(14);
                private float lift, focus;
                internal bool Error;

                internal EntryField(UnitMaster master, Panel parent, TextBox text, bool searchField)
                {
                    view = master; input = text; filter = searchField;
                    DoubleBuffered = ResizeRedraw = true;
                    var app = master.app;
                    BackColor = app.Surface;
                    Cursor = Cursors.IBeam;
                    label = text == master.code ? "UOM code" : "UOM name";
                    text.BorderStyle = BorderStyle.None;
                    text.Font = Face(15);
                    text.BackColor = app.Paper; text.ForeColor = app.Ink;
                    Controls.Add(text);
                    parent.Controls.Add(this);
                    if (filter)
                    {
                        placeholder = Caption(this, "Search code or name", 35, 6, 165, 24, 13, app.Muted);
                        placeholder.BackColor = app.Paper;
                        placeholder.Click += delegate { input.Focus(); };
                        placeholder.BringToFront();
                    }
                    timer.Tick += delegate { Step(false); };
                    Click += delegate { input.Focus(); };
                    text.GotFocus += delegate { Pulse(); };
                    text.LostFocus += delegate { Pulse(); };
                    text.TextChanged += delegate
                    {
                        Error = false;
                        if (!filter && (view.invalid || view.motion.Enabled)) view.SetModeHint();
                        Pulse();
                    };
                    Resize += delegate { Step(true); };
                }

                private void Pulse()
                {
                    if (filter) placeholder.Visible = !input.Focused && input.TextLength == 0;
                    if (!Visible || !SystemInformation.IsMenuAnimationEnabled) Step(true);
                    else { Step(false); timer.Start(); }
                }

                private void Step(bool instant)
                {
                    float goal = input.Focused ? 1f : 0f;
                    float target = input.Focused || input.TextLength > 0 ? 1f : 0f;
                    focus += (goal - focus) * .32f;
                    lift += (target - lift) * .32f;
                    if (instant || (Math.Abs(focus - goal) < .025f && Math.Abs(lift - target) < .025f))
                    {
                        focus = goal; lift = target; timer.Stop();
                    }
                    int x = filter ? 35 : 13;
                    int y = filter ? (Height - input.PreferredHeight) / 2 : (lift < .4f ? 30 : 25);
                    input.SetBounds(x, y, Math.Max(1, Width - x - (filter ? 9 : 31)), input.PreferredHeight);
                    Invalidate();
                }

                protected override void OnPaint(PaintEventArgs e)
                {
                    if (Width < 28 || Height < 20) return;
                    var app = view.app;
                    var g = e.Graphics; g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    var color = Error ? view.warning : app.Accent;
                    Color neutral = app.dark ? Color.FromArgb(62, 84, 108) : Color.FromArgb(208, 221, 232);
                    using (var shape = ScreenBrowser.Round(new Rectangle(2, 2, Width - 5, Height - 5), 9))
                    using (var bg = new SolidBrush(app.Paper))
                    using (var border = new Pen(Error ? color : Mix(neutral, color, focus), 1 + focus))
                    {
                        if (focus > 0) using (var glow = new Pen(Color.FromArgb((int)(45 * focus), color), 5)) g.DrawPath(glow, shape);
                        g.FillPath(bg, shape); g.DrawPath(border, shape);
                    }
                    if (filter) { Glyph(g, "search", 12, (Height - 16) / 2, app.Muted); return; }
                    var font = lift > .45f ? small : large;
                    int y = (int)(13 - lift * 7);
                    var flags = TextFormatFlags.NoPadding | TextFormatFlags.SingleLine;
                    TextRenderer.DrawText(g, label, font, new Point(13, y), Error ? color : Mix(app.Muted, color, focus), flags);
                    int mark = TextRenderer.MeasureText(g, label, font, new Size(150, 24), flags).Width + 17;
                    TextRenderer.DrawText(g, "*", small, new Point(mark, y), view.warning, flags);
                    if (Error) TextRenderer.DrawText(g, "!", large, new Point(Width - 21, 20), view.warning);
                    else if (input.TextLength > 0 && !input.ReadOnly && !input.Focused)
                        Glyph(g, "save", Width - 25, Height / 2 - 8, app.Accent);
                }

                protected override void Dispose(bool disposing)
                {
                    if (disposing) { timer.Dispose(); small.Dispose(); large.Dispose(); }
                    base.Dispose(disposing);
                }
            }

            private void SetModeHint()
            {
                motion.Stop(); invalid = false;
                message.Left = 18;
                message.ForeColor = app.Muted;
                message.Text = editing == null ? "Both fields are required. Use Tools to save a snapshot." : "Editing " + editing + "   /   The code stays fixed.";
                message.BackColor = app.Surface;
                savedCode = null;
                grid.Invalidate();
            }

            private void Animate()
            {
                long ms = clock.ElapsedMilliseconds;
                float t = Math.Min(1f, ms / 210f);
                float fade = Math.Min(1f, (2650 - ms) / 280f);
                if (ms >= 2650) { SetModeHint(); return; }
                message.Left = 18 + (int)(24 * (1 - t) * (1 - t));
                message.ForeColor = Mix(app.Surface, app.Accent, Math.Min(t, fade));
                if (savedCode != null)
                {
                    grid.Invalidate();
                    if (ms > 1250) savedCode = null;
                }
            }

            private void ErrorAt(TextBox input, string text)
            {
                var field = (EntryField)input.Parent;
                field.Error = true;
                field.Invalidate();
                Notify(text, true);
                input.Focus(); input.SelectAll();
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing) motion.Dispose();
                base.Dispose(disposing);
            }

            private static void Glyph(Graphics g, string icon, int x, int y, Color color)
            {
                var state = g.Save();
                g.TranslateTransform(x, y);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using (var pen = new Pen(color, 1.7f))
                {
                    pen.StartCap = pen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                    switch (icon)
                    {
                        case "tabs":
                            g.DrawRectangle(pen, 1, 5, 11, 9);
                            g.DrawLines(pen, new[] { new Point(4,2), new Point(15,2), new Point(15,11) }); break;
                        case "sun":
                            g.DrawEllipse(pen, 4,4,8,8);
                            for (int ray = 0; ray < 8; ray++) {
                                double angle = ray * Math.PI / 4;
                                float dx = (float)Math.Cos(angle), dy = (float)Math.Sin(angle);
                                g.DrawLine(pen, 8 + 6*dx, 8 + 6*dy, 8 + 8*dx, 8 + 8*dy);
                            }
                            break;
                        case "moon":
                            g.DrawArc(pen, 1,1,14,14,18,234);
                            g.DrawBezier(pen, 6,1, 3,8, 10,13, 15,10); break;
                        case "filter":
                            for (int n = 0; n < 3; n++) g.DrawLine(pen, 1 + 2*n, 4 + n*4, 15 - 2*n, 4 + n*4);
                            break;
                        case "prev": case "next":
                            int end = icon == "prev" ? 11 : 5;
                            g.DrawLines(pen, new[] { new Point(end, 2), new Point(16 - end, 8), new Point(end, 14) });
                            break;
                        case "save":
                            g.DrawLines(pen, new[] { new Point(1,8), new Point(6,13), new Point(15,3) }); break;
                        case "cancel":
                            g.DrawLine(pen, 3,3,13,13); g.DrawLine(pen, 3,13,13,3); break;
                        case "search":
                            g.DrawEllipse(pen, 1,1,10,10); g.DrawLine(pen, 10,10,15,15); break;
                        case "export":
                            g.DrawLine(pen, 8,1,8,11); g.DrawLine(pen, 4,7,8,11); g.DrawLine(pen, 8,11,12,7);
                            g.DrawLine(pen, 2,15,14,15); break;
                        case "edit":
                            g.DrawPolygon(pen, new[] { new Point(2,14), new Point(3,10), new Point(12,1), new Point(15,4), new Point(6,13) });
                            g.DrawLine(pen, 10,3,13,6); break;
                        case "delete":
                            g.DrawLine(pen, 1,4,15,4); g.DrawLine(pen, 6,1,10,1);
                            g.DrawLines(pen, new[] { new Point(3,4), new Point(4,15), new Point(12,15), new Point(13,4) });
                            g.DrawLine(pen, 8,7,8,12); break;
                        case "clear":
                            g.DrawArc(pen, 2,2,12,12,215,285); g.DrawLine(pen, 1,2,1,6); g.DrawLine(pen, 1,6,5,6); break;
                        default:
                            for (int i = 0; i < 4; i++) g.DrawRectangle(pen, 1 + i % 2 * 8, 1 + i / 2 * 8, 5, 5);
                            break;
                    }
                }
                g.Restore(state);
            }

            internal sealed class UnitButton : Button
            {
                private readonly Desk app;
                private readonly string icon;
                private readonly bool primary;
                private readonly Timer pulse = new Timer { Interval = 16 };
                private int level;
                private bool hover;
                internal UnitButton(Desk owner, Control parent, string label, string symbol, bool filled, Action action)
                {
                    app = owner; icon = symbol; primary = filled;
                    SetStyle(ControlStyles.SupportsTransparentBackColor, true);
                    DoubleBuffered = true; FlatStyle = FlatStyle.Flat; FlatAppearance.BorderSize = 0;
                    BackColor = parent is Banner ? Color.Transparent : parent.BackColor; Font = Face(13, true); Cursor = Cursors.Hand;
                    Text = label; Click += delegate { action(); };
                    MouseEnter += delegate { hover = true; if (SystemInformation.IsMenuAnimationEnabled) pulse.Start(); else { level = 7; Invalidate(); } };
                    MouseLeave += delegate { hover = false; if (SystemInformation.IsMenuAnimationEnabled) pulse.Start(); else { level = 0; Invalidate(); } };
                    pulse.Tick += delegate
                    {
                        level = Math.Min(7, Math.Max(0, level + (hover ? 1 : -1)));
                        if (level == 7 || level == 0) pulse.Stop();
                        Invalidate();
                    };
                    parent.Controls.Add(this);
                }

                protected override void OnPaint(PaintEventArgs e)
                {
                    if (Width < 20 || Height < 20) return;
                    var g = e.Graphics;
                    var header = Parent as Banner;
                    if (header == null) g.Clear(BackColor);
                    else
                    {
                        // Match the banner under the rounded corners on every hover frame.
                        var state = g.Save();
                        try
                        {
                            g.TranslateTransform(-Left, -Top);
                            header.PaintGradient(g);
                        }
                        finally { g.Restore(state); }
                    }
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    Color start = primary ? app.Jade : app.Surface, end = primary ? ControlPaint.Dark(app.Jade, .2f) : app.Hover;
                    int n = Enabled ? level : 0;
                    Color fill = Color.FromArgb((start.R * (7 - n) + end.R * n) / 7,
                        (start.G * (7 - n) + end.G * n) / 7, (start.B * (7 - n) + end.B * n) / 7);
                    Color ink = !Enabled ? app.Muted : primary ? Color.White : app.Ink;
                    using (var shape = ScreenBrowser.Round(new Rectangle(1, 1, Width - 3, Height - 3), 8))
                    using (var brush = new SolidBrush(fill))
                    using (var edge = new Pen(Focused ? app.Accent : primary ? fill :
                        app.dark ? Color.FromArgb(63, 84, 109) : Color.FromArgb(204, 217, 230), Focused ? 2 : 1))
                    {
                        g.FillPath(brush, shape); g.DrawPath(edge, shape);
                    }
                    Glyph(g, icon, 12, (Height - 16) / 2, ink);
                    TextRenderer.DrawText(g, Text, Font, new Rectangle(32, 0, Width - 34, Height), ink,
                        TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                    if (Focused && primary) ControlPaint.DrawFocusRectangle(g, new Rectangle(5, 5, Width - 10, Height - 10), Color.White, app.Jade);
                }

                protected override void Dispose(bool disposing)
                {
                    if (disposing) pulse.Dispose();
                    base.Dispose(disposing);
                }
            }

            private void PaintAction(object sender, DataGridViewCellPaintingEventArgs e)
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 2) return;
                if (e.RowIndex != hoverRow && !grid.Rows[e.RowIndex].Selected &&
                    (savedCode == null || savedCode != Convert.ToString(grid.Rows[e.RowIndex].Cells[0].Value))) e.PaintBackground(e.ClipBounds, true);
                var r = Rectangle.Inflate(e.CellBounds, -5, -4);
                bool edit = e.ColumnIndex == 2;
                Color ink = edit ? app.Accent : warning;
                if (hoverCol == e.ColumnIndex && hoverRow == e.RowIndex || grid.Focused &&
                    grid.CurrentCellAddress.X == e.ColumnIndex && grid.CurrentCellAddress.Y == e.RowIndex)
                {
                    using (var brush = new SolidBrush(Color.FromArgb(34, ink)))
                    using (var shape = ScreenBrowser.Round(r, 6)) e.Graphics.FillPath(brush, shape);
                }
                Glyph(e.Graphics, edit ? "edit" : "delete", r.Left + 7, r.Top + (r.Height - 16) / 2, ink);
                TextRenderer.DrawText(e.Graphics, edit ? "Edit" : "Delete", grid.Font,
                    new Rectangle(r.Left + 26, r.Top, r.Width - 26, r.Height), ink, TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
                e.Handled = true;
            }

            private void Notify(string text, bool error)
            {
                motion.Stop();
                if (error) savedCode = null;
                invalid = error;
                message.Left = 18;
                message.ForeColor = error ? warning : app.Accent;
                message.Text = error ? text : "✓  " + text;
                if (!error)
                {
                    clock.Restart();
                    if (SystemInformation.IsMenuAnimationEnabled) { motion.Interval = 16; Animate(); motion.Start(); }
                    else { savedCode = null; }
                }
            }

            private void SetMode()
            {
                caption.Text = editing == null ? "Add unit" : "Edit unit";
                submit.Text = editing == null ? "Save" : "Update";
                code.ReadOnly = editing != null;
                code.ForeColor = editing == null ? app.Ink : app.Muted;
                SetModeHint();
            }

            private void Fill()
            {
                string term = search.Text.Trim();
                var filtered = app.units.Where(p =>
                    (scope != 2 && p.Key.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (scope != 1 && p.Value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0));
                Func<KeyValuePair<string,string>,string> key = p => sortedBy == 0 ? p.Key : p.Value;
                matches.Clear();
                matches.AddRange(reverse ? filtered.OrderByDescending(key, StringComparer.OrdinalIgnoreCase) :
                    filtered.OrderBy(key, StringComparer.OrdinalIgnoreCase));
                pageIndex = Math.Min(pageIndex, maxPage);
                RenderPage();
            }

            private void RenderPage()
            {
                hoverRow = hoverCol = -1;
                grid.Cursor = Cursors.Default;
                grid.Rows.Clear();
                foreach (var pair in matches.Skip(pageIndex * PageSize).Take(PageSize))
                    grid.Rows.Add(pair.Key, pair.Value);
                grid.ClearSelection();
                for (int i = 0; i < 2; i++) grid.Columns[i].HeaderCell.SortGlyphDirection =
                    i == sortedBy ? (reverse ? SortOrder.Descending : SortOrder.Ascending) : SortOrder.None;
                total.Text = "Units   /   " + matches.Count + " of " + app.units.Count;
                bool many = maxPage > 0;
                previous.Visible = next.Visible = pageNumber.Visible = many;
                previous.Enabled = pageIndex > 0; next.Enabled = pageIndex < maxPage;
                pageNumber.Text = (pageIndex + 1) + " / " + (maxPage + 1);
                foot.Text = matches.Count == 0 ? (app.units.Count == 0 ? "Add a unit above to start." : "No matching units. Select Show all to clear the filter.") :
                    "Ctrl+F   Search      ·      Ctrl+S   Save      ·      Esc   Cancel      ·      F1   Show all";
                undo.Enabled = app.unitHistory.Count > 0;
                export.Enabled = matches.Count > 0;
                ArrangeUnits();
            }

            private void ChangePage(int step)
            {
                pageIndex = Math.Max(0, Math.Min(maxPage, pageIndex + step));
                RenderPage();
            }

            private void PaintRow(object sender, DataGridViewRowPrePaintEventArgs e)
            {
                if (e.RowIndex < 0 || e.RowIndex >= grid.Rows.Count) return;
                var row = grid.Rows[e.RowIndex];
                bool saved = savedCode != null && savedCode == Convert.ToString(row.Cells[0].Value);
                bool current = e.RowIndex == hoverRow || row.Selected;
                if (!current && !saved) return;
                Color color = current ? app.Hover : e.RowIndex % 2 == 0 ? app.Surface : app.Paper;
                if (saved) color = Mix(color, app.Accent, .28f * Math.Max(0, 1 - clock.ElapsedMilliseconds / 1250f));
                e.PaintParts &= ~(DataGridViewPaintParts.Background | DataGridViewPaintParts.SelectionBackground);
                using (var bg = new SolidBrush(color)) e.Graphics.FillRectangle(bg, e.RowBounds);
                using (var line = new SolidBrush(app.Accent)) e.Graphics.FillRectangle(line, e.RowBounds.Left, e.RowBounds.Top, 3, e.RowBounds.Height);
            }

            private void OpenExport()
            {
                var menu = app.CreateThemeMenu();
                menu.Items.Add("Excel workbook (.xml)", null, delegate { ExportExcel(); });
                menu.Items.Add("CSV (.csv)", null, delegate { ExportRows(); });
                menu.Items.Add("Print / Save as PDF", null, delegate { PrintRows(); });
                menu.Closed += delegate { if (IsHandleCreated && !Disposing) BeginInvoke((Action)menu.Dispose); };
                menu.Show(export, new Point(0, export.Height));
            }

            private void ExportExcel()
            {
                using (var save = new SaveFileDialog { Filter = "Excel 2003 XML spreadsheet (*.xml)|*.xml",
                    DefaultExt = "xml", FileName = "ISmart-UOM.xml", OverwritePrompt = true })
                {
                    if (save.ShowDialog(app) != DialogResult.OK) return;
                    try
                    {
                        const string ns = "urn:schemas-microsoft-com:office:spreadsheet";
                        using (var writer = System.Xml.XmlWriter.Create(save.FileName))
                        {
                            writer.WriteProcessingInstruction("mso-application", "progid=\"Excel.Sheet\"");
                            writer.WriteStartElement("ss", "Workbook", ns);
                            writer.WriteStartElement("ss", "Worksheet", ns);
                            writer.WriteAttributeString("ss", "Name", ns, "Units");
                            writer.WriteStartElement("ss", "Table", ns);
                            foreach (string width in new[] { "140", "340" })
                            {
                                writer.WriteStartElement("ss", "Column", ns);
                                writer.WriteAttributeString("ss", "Width", ns, width);
                                writer.WriteEndElement();
                            }
                            var header = new KeyValuePair<string,string>("UOM Code", "UOM Name");
                            foreach (var pair in new[] { header }.Concat(matches))
                            {
                                writer.WriteStartElement("ss", "Row", ns);
                                foreach (string text in new[] { pair.Key, pair.Value })
                                {
                                    writer.WriteStartElement("ss", "Cell", ns);
                                    writer.WriteStartElement("ss", "Data", ns);
                                    writer.WriteAttributeString("ss", "Type", ns, "String");
                                    writer.WriteString(text);
                                    writer.WriteEndElement(); writer.WriteEndElement();
                                }
                                writer.WriteEndElement();
                            }
                            writer.WriteEndElement(); writer.WriteEndElement(); writer.WriteEndElement();
                        }
                        Notify("Exported " + matches.Count + " units to " + Path.GetFileName(save.FileName), false);
                    }
                    catch (Exception ex) { Notify(ex.Message, true); }
                }
            }

            private void PrintRows()
            {
                try
                {
                    using (var doc = new System.Drawing.Printing.PrintDocument())
                    using (var dialog = new PrintDialog { Document = doc, UseEXDialog = true })
                    using (var header = new Font("Segoe UI", 14, FontStyle.Bold))
                    using (var font = new Font("Segoe UI", 10))
                    {
                        int index = 0;
                        doc.DocumentName = "ISmart UOM";
                        doc.PrintPage += delegate(object sender, System.Drawing.Printing.PrintPageEventArgs e)
                        {
                            var area = e.MarginBounds;
                            if (area.Height < 180 || area.Width < 250) throw new InvalidOperationException("Choose a larger paper size.");
                            int x = area.X, y = area.Y, first = area.Width / 3;
                            var g = e.Graphics;
                            g.DrawString("ISmart   /   UOM Master    ·    Demo", header, Brushes.Black, x, y);
                            y += 40;
                            g.DrawString("UOM code", font, Brushes.Black, x, y);
                            g.DrawString("UOM name", font, Brushes.Black, x + first, y);
                            y += 25;
                            int start = index;
                            while (index < matches.Count)
                            {
                                var row = matches[index];
                                float needed = Math.Max(g.MeasureString(row.Key, font, first - 8).Height,
                                    g.MeasureString(row.Value, font, area.Width - first).Height);
                                int h = (int)Math.Ceiling(needed) + 12;
                                if (y + h > area.Bottom)
                                {
                                    if (start == index) throw new InvalidOperationException("Choose a larger paper size.");
                                    break;
                                }
                                g.DrawLine(Pens.LightGray, x, y, area.Right, y);
                                g.DrawString(row.Key, font, Brushes.Black, new RectangleF(x, y + 4, first - 8, h - 4));
                                g.DrawString(row.Value, font, Brushes.Black, new RectangleF(x + first, y + 4, area.Width - first, h - 4));
                                y += h; index++;
                            }
                            e.HasMorePages = index < matches.Count;
                        };
                        if (dialog.ShowDialog(app) == DialogResult.OK) doc.Print();
                    }
                }
                catch (Exception ex) { Notify(ex.Message, true); }
            }

            private void ResetEditor()
            {
                editing = null; code.Clear(); name.Clear();
                ((EntryField)codeBox).Error = ((EntryField)nameBox).Error = false;
                codeBox.Invalidate(); nameBox.Invalidate(); SetMode(); code.Focus();
            }

            private void ShowAll()
            {
                pageIndex = 0; search.Clear(); Fill(); grid.Focus();
            }

            private bool CanDiscard()
            {
                if (editing == null && code.Text.Trim() == "" && name.Text.Trim() == "") return true;
                if (editing != null && app.units.ContainsKey(editing) && app.units[editing] == name.Text) return true;
                return MessageBox.Show(app, "Discard the current draft?", "UOM", MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
            }

            private void BeginEdit(string key)
            {
                if (key == editing || !CanDiscard()) return;
                editing = key; code.Text = key; name.Text = app.units[key];
                SetMode(); name.Focus(); name.SelectAll();
            }

            private void SaveUnit()
            {
                string key = code.Text.Trim().ToUpperInvariant(), value = name.Text.Trim();
                if (key == "") { ErrorAt(code, "Enter a UOM code."); return; }
                if (value == "") { ErrorAt(name, "Enter a UOM name."); return; }
                if (editing == null && app.units.ContainsKey(key))
                {
                    ErrorAt(code, "That code already exists. Select Edit to change its name."); return;
                }
                if (app.units.Any(p => !String.Equals(p.Key, editing, StringComparison.OrdinalIgnoreCase) &&
                    String.Equals(p.Value, value, StringComparison.OrdinalIgnoreCase)))
                {
                    ErrorAt(name, "That UOM name is already in use."); return;
                }
                bool update = editing != null;
                if (update && app.units[key] == value) { ResetEditor(); Notify("No changes to save.", false); return; }
                app.unitHistory.Push(new KeyValuePair<string,string>(key, update ? app.units[key] : null));
                app.units[key] = value;
                search.Clear(); Fill(); ResetEditor();
                pageIndex = Math.Max(0, matches.FindIndex(p => p.Key == key)) / PageSize;
                RenderPage(); savedCode = key;
                foreach (DataGridViewRow row in grid.Rows)
                    if (Convert.ToString(row.Cells[0].Value) == key) { grid.CurrentCell = row.Cells[0]; break; }
                Notify(key + (update ? " updated for this session." : " added for this session."), false);
            }

            private void DeleteUnit(string key)
            {
                if (app.UnitInUse(key)) { Notify("Used by Item Details. Change the item units first.", true); return; }
                if (MessageBox.Show(app, "Delete " + key + " (" + app.units[key] + ") from this demo?", "Delete unit",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                if (editing == key && !CanDiscard()) return;
                if (editing == key) ResetEditor();
                app.unitHistory.Push(new KeyValuePair<string,string>(key, app.units[key]));
                app.units.Remove(key); Fill(); Notify(key + " deleted from this session.", false);
            }

            private void UndoUnit()
            {
                if (app.unitHistory.Count == 0) return;
                var item = app.unitHistory.Peek();
                if (item.Value == null && app.UnitInUse(item.Key)) { Notify("This unit is used by Item Details.", true); return; }
                if (editing == item.Key)
                {
                    if (!CanDiscard()) return;
                    ResetEditor();
                }
                RestoreUnit(app.units, app.unitHistory.Pop());
                search.Clear();
                Fill();
                int index = matches.FindIndex(p => p.Key == item.Key);
                if (index >= 0)
                {
                    pageIndex = index / PageSize;
                    RenderPage();
                    savedCode = item.Key;
                    grid.CurrentCell = grid.Rows[index % PageSize].Cells[0];
                }
                Notify("Undid the last change to " + item.Key + ".", false);
            }

            private static string Csv(string text)
            {
                if (text.Length > 0 && "=+-@".IndexOf(text[0]) >= 0) text = "'" + text;
                return "\"" + text.Replace("\"", "\"\"") + "\"";
            }

            private void ExportRows()
            {
                if (grid.RowCount == 0) return;
                using (var dialog = new SaveFileDialog { Filter = "CSV file (*.csv)|*.csv", DefaultExt = "csv",
                    FileName = "ISmart-UOM-" + DateTime.Today.ToString("yyyyMMdd") + ".csv", OverwritePrompt = true })
                {
                    if (dialog.ShowDialog(app) != DialogResult.OK) return;
                    try
                    {
                        var lines = new List<string> { "UOM Code,UOM Name" };
                        foreach (var pair in matches) lines.Add(Csv(pair.Key) + "," + Csv(pair.Value));
                        File.WriteAllLines(dialog.FileName, lines.ToArray(), new System.Text.UTF8Encoding(true));
                        Notify("Exported " + matches.Count + " units to " + Path.GetFileName(dialog.FileName), false);
                    }
                    catch (IOException ex) { Notify(ex.Message, true); }
                    catch (UnauthorizedAccessException ex) { Notify(ex.Message, true); }
                }
            }

            protected override bool ProcessCmdKey(ref Message msg, Keys key)
            {
                if (key == (Keys.Control | Keys.Shift | Keys.Z)) { UndoUnit(); return true; }
                if (key == (Keys.Control | Keys.S)) { SaveUnit(); return true; }
                if (key == (Keys.Control | Keys.F)) { search.Focus(); search.SelectAll(); return true; }
                if (key == Keys.F1) { ShowAll(); return true; }
                if (key == Keys.Escape) { if (CanDiscard()) ResetEditor(); return true; }
                return base.ProcessCmdKey(ref msg, key);
            }
        }
    }
}
