using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

namespace SWOT_MFG
{
    internal static class WorkspaceStyle
    {
        internal static readonly Color Ink = Color.FromArgb(18, 34, 58);
        internal static readonly Color Accent = Color.FromArgb(0, 107, 99);
        internal static readonly Color Paper = Color.FromArgb(241, 245, 249);
        internal static readonly Color Muted = Color.FromArgb(75, 95, 118);

        internal static Font Face(float points, bool bold)
        {
            return new Font("Segoe UI", points, bold ? FontStyle.Bold : FontStyle.Regular);
        }

        internal static Label Caption(string text, float size, Color color)
        {
            return new Label { Text = text, ForeColor = color, Font = Face(size, true),
                AutoEllipsis = true, UseMnemonic = false, TextAlign = ContentAlignment.MiddleLeft,
                BackColor = Color.Transparent };
        }

        internal static void Style(Button b, string text, bool primary)
        {
            b.BackgroundImage = null;
            b.Image = null;
            b.Text = text;
            b.Font = Face(10, true);
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.BackColor = primary ? Accent : Color.White;
            b.ForeColor = primary ? Color.White : Ink;
            b.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(0, 84, 80) : Color.FromArgb(218, 240, 237);
            b.Cursor = Cursors.Hand;
        }
    }

    public partial class FrmLoginNew
    {
        // Keep the original fields directly on the form for SW.ValidateForm.
        private void StyleSignIn()
        {
            SuspendLayout();
            DoubleBuffered = true;
            BackgroundImage = null;
            BackColor = Color.White;
            Text = "ISmart ERP | Sign in";
            var brand = WorkspaceStyle.Caption("ISmart   /   ERP", 16, Color.White);
            var title = WorkspaceStyle.Caption("Sign in", 24, WorkspaceStyle.Ink);
            var hint = WorkspaceStyle.Caption("Select your financial year to continue.", 10, WorkspaceStyle.Muted);
            Controls.AddRange(new Control[] { brand, title, hint });
            var labels = new[] { LblUserName, LblPassword, label1 };
            var fields = new Control[] { TxtUserName, TxtPassword, cmbAccYear };
            LblUserName.Text = "Username";
            LblPassword.Text = "Password";
            label1.Text = "Financial year";
            for (int i = 0; i < fields.Length; i++)
            {
                labels[i].AutoSize = false;
                labels[i].Font = WorkspaceStyle.Face(10, true);
                labels[i].ForeColor = WorkspaceStyle.Ink;
                fields[i].AccessibleName = labels[i].Text;
                fields[i].Font = WorkspaceStyle.Face(12, false);
                fields[i].BackColor = WorkspaceStyle.Paper;
                fields[i].ForeColor = WorkspaceStyle.Ink;
            }
            WorkspaceStyle.Style(BtnSubmit, "&Sign in", true);
            WorkspaceStyle.Style(BtnCancel, "&Cancel", false);
            foreach (Control c in Controls) c.Anchor = AnchorStyles.Left | AnchorStyles.Top;

            int split = 0;
            Action arrange = delegate
            {
                int w = ClientSize.Width, h = ClientSize.Height;
                float scale = Math.Max(1f, TxtUserName.Height / 29f);
                split = w >= 880 * scale ? (int)(w * .42) : 0;
                int width = Math.Min((int)(360 * scale), Math.Max(120, w - split - 56));
                int x = split + (w - split - width) / 2;
                int row = Math.Min((int)(80 * scale), Math.Max(TxtUserName.Height + 30, (h - 160) / 3));
                int y = Math.Max(8, (h - 5 * row - 30) / 2);
                brand.ForeColor = split == 0 ? WorkspaceStyle.Accent : Color.White;
                brand.SetBounds(split == 0 ? x : split / 7, split == 0 ? y : h / 3, split == 0 ? width : split * 5 / 7, row / 2);
                if (split == 0) y += row / 2;
                title.SetBounds(x, y, width, row * 2 / 3);
                hint.SetBounds(x, y + row * 2 / 3, width, row / 3);
                y += row + 14;
                for (int i = 0; i < fields.Length; i++)
                {
                    labels[i].SetBounds(x, y, width, row / 3);
                    fields[i].SetBounds(x, y + row / 3, width, fields[i].Height);
                    y += row;
                }
                BtnCancel.SetBounds(x, y, width / 3, row * 3 / 5);
                BtnSubmit.SetBounds(x + width / 3 + 8, y, width - width / 3 - 8, row * 3 / 5);
                Invalidate();
            };
            Paint += delegate(object sender, PaintEventArgs e)
            {
                if (split == 0 || ClientSize.Height < 1) return;
                var bounds = new Rectangle(0, 0, split, ClientSize.Height);
                using (var fill = new LinearGradientBrush(bounds, WorkspaceStyle.Ink, WorkspaceStyle.Accent, 55f))
                    e.Graphics.FillRectangle(fill, bounds);
                var saved = e.Graphics.Save();
                e.Graphics.SetClip(bounds);
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var pen = new Pen(Color.FromArgb(52, Color.White), 2))
                    for (int i = 0; i < 16; i++)
                        e.Graphics.DrawEllipse(pen, -split / 3 + i * 17, bounds.Height * 2 / 3 + i * 6, split, split);
                e.Graphics.Restore(saved);
            };
            ClientSizeChanged += delegate { arrange(); };
            ResumeLayout(true);
            arrange();
        }
    }

    internal sealed partial class ModuleWorkspace : Panel
    {
        private sealed class Entry
        {
            internal Control Source;
            internal string Name, Group;
            internal EventHandler Open;
            internal Button Launch, Pin;
            internal Panel Card;
            internal bool Favorite;
            internal bool Allowed { get { return !Source.IsDisposed && Source.Visible && Source.Enabled; } }
        }

        private readonly List<Entry> entries = new List<Entry>();
        private readonly List<Entry> recent = new List<Entry>();
        private readonly TextBox search = new TextBox();
        private readonly FlowLayoutPanel grid = new FlowLayoutPanel();
        private readonly Label summary = WorkspaceStyle.Caption("", 10, WorkspaceStyle.Muted);
        private readonly Button[] filters = new Button[3];
        private readonly Label identity;
        private readonly Button menu = new Button();
        private readonly Button findScreen = new Button();
        private readonly Button classic = new Button(), exit = new Button();
        private readonly Label logo = WorkspaceStyle.Caption("ISmart   /   ERP", 14, Color.White);
        private readonly Label title = WorkspaceStyle.Caption("Workspace", 22, WorkspaceStyle.Ink);
        private readonly Panel header = new Panel();
        private int mode;

        internal ModuleWorkspace(Form owner, string user, Action signOut)
        {
            DoubleBuffered = true;
            Dock = DockStyle.Fill;
            BackColor = WorkspaceStyle.Paper;
            header.TabIndex = 10;
            grid.TabIndex = 5;
            header.BackColor = WorkspaceStyle.Ink;
            identity = WorkspaceStyle.Caption(user, 10, Color.White);
            WorkspaceStyle.Style(classic, "Classic home", false);
            WorkspaceStyle.Style(exit, "Sign out", true);
            classic.Click += delegate { Hide(); };
            exit.Click += delegate { signOut(); };
            header.Controls.AddRange(new Control[] { logo, identity, classic, exit });
            search.Font = WorkspaceStyle.Face(12, false);
            search.AccessibleName = "Search modules";
            search.TabIndex = 0;
            search.TextChanged += delegate { RefreshCards(); };
            search.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; search.Clear(); }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    var first = Matches().FirstOrDefault();
                    if (first != null) OpenEntry(first);
                }
            };
            WorkspaceStyle.Style(menu, "☰  Menu", true);
            menu.Click += delegate { ModuleDrawer.Toggle(owner); };
            header.Controls.Add(menu);
            WorkspaceStyle.Style(findScreen, "Find screen   Ctrl+Shift+F", true);
            findScreen.Click += delegate { ScreenFinder.Open(owner, search.Text.Trim()); };
            Controls.Add(findScreen);
            grid.AutoScroll = true;
            Controls.AddRange(new Control[] { header, title, search, summary, grid });
            string[] names = { "All modules", "Favorites", "Recent" };
            for (int i = 0; i < filters.Length; i++)
            {
                int index = i;
                Button b = filters[i] = new Button();
                WorkspaceStyle.Style(b, names[i], false);
                b.TabIndex = i + 1;
                b.Click += delegate { mode = index; RefreshCards(); };
                Controls.Add(b);
            }
            InitInsights(owner);
            Resize += delegate { Arrange(); };
            owner.Controls.Add(this);
            owner.Activated += delegate { if (Visible) RefreshCards(); };
            owner.KeyPreview = true;
            owner.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyData == (Keys.Control | Keys.Shift | Keys.M))
                {
                    e.SuppressKeyPress = true;
                    ModuleDrawer.Toggle(owner);
                    return;
                }
                if (e.KeyData == (Keys.Control | Keys.Shift | Keys.F))
                {
                    e.SuppressKeyPress = true;
                    ScreenFinder.Open(owner, "");
                    return;
                }
                if (e.KeyData != (Keys.Control | Keys.K)) return;
                e.SuppressKeyPress = true;
                ShowWorkspace();
            };
        }

        internal void ShowWorkspace()
        {
            Show();
            BringToFront();
            SelectSection(0);
            search.Focus();
            search.SelectAll();
        }

        internal void Add(Control source, string name, string group, EventHandler open)
        {
            var entry = new Entry { Source = source, Name = name, Group = group, Open = open,
                Card = new Panel { BackColor = Color.White, Margin = new Padding(0, 0, 14, 14) },
                Launch = new Button(), Pin = new Button() };
            var category = WorkspaceStyle.Caption(group.ToUpperInvariant(), 9, WorkspaceStyle.Accent);
            WorkspaceStyle.Style(entry.Launch, name, false);
            entry.Launch.TabIndex = 0;
            entry.Pin.TabIndex = 1;
            entry.Launch.UseMnemonic = false;
            entry.Launch.TextAlign = ContentAlignment.MiddleLeft;
            entry.Launch.Padding = new Padding(10, 0, 0, 0);
            entry.Launch.Click += delegate { OpenEntry(entry); };
            WorkspaceStyle.Style(entry.Pin, "☆", false);
            entry.Pin.Font = new Font("Segoe UI Symbol", 15);
            entry.Favorite = pins.Contains(name);
            entry.Pin.Click += delegate
            {
                entry.Favorite = !entry.Favorite;
                if (entry.Favorite) pins.Add(name); else pins.Remove(name);
                Preferences(true);
                RefreshCards();
            };
            entry.Card.Controls.AddRange(new Control[] { entry.Launch, entry.Pin, category });
            entry.Card.Resize += delegate
            {
                int w = entry.Card.Width, h = entry.Card.Height;
                category.SetBounds(14, 0, w - 66, h / 2);
                entry.Pin.SetBounds(w - 48, 0, 48, h / 2);
                entry.Launch.SetBounds(0, h / 2, w, h - h / 2);
            };
            grid.Controls.Add(entry.Card);
            entries.Add(entry);
            if (history.Contains(name))
            {
                recent.Add(entry);
                recent.Sort((a, b) => history.IndexOf(a.Name).CompareTo(history.IndexOf(b.Name)));
            }
        }

        private IEnumerable<Entry> Matches()
        {
            string term = search.Text.Trim();
            return (mode == 2 ? recent : entries).Where(item => item.Allowed &&
                (mode != 1 || item.Favorite) &&
                (item.Name + " " + item.Group).IndexOf(term, StringComparison.CurrentCultureIgnoreCase) >= 0);
        }

        internal void CollectModules(List<ScreenChoice> choices, List<string> loaded)
        {
            foreach (var candidate in entries)
            {
                var entry = candidate;
                if (!entry.Allowed) continue;
                string name = entry.Name == "Order process" ? "Marketing" : entry.Name;
                if (loaded.Contains(name)) continue;
                choices.Add(new ScreenChoice {
                    Label = "Open module   /   " + entry.Name,
                    Keywords = name + " " + ScreenKeywords.For(entry.Name),
                    Select = delegate(string term)
                    {
                        if (!entry.Allowed) return;
                        var before = Application.OpenForms.Cast<Form>().Where(f => f.Visible).ToList();
                        OpenEntry(entry);
                        if (term.Length == 0 || IsDisposed || entry.Name.IndexOf(term, StringComparison.CurrentCultureIgnoreCase) >= 0) return;
                        // Let the module finish loading its user-specific ribbon before searching it.
                        foreach (var candidateWindow in Application.OpenForms.Cast<Form>().ToArray())
                        {
                            var target = candidateWindow;
                            if (!target.Visible || !target.TopLevel || before.Contains(target)) continue;
                            target.BeginInvoke((Action)delegate
                            {
                                if (target.IsDisposed || !target.Visible || !target.Enabled) return;
                                var bar = target.Controls.OfType<ScreenNavigation>().FirstOrDefault();
                                if (bar != null && bar.Module == name && Form.ActiveForm == target)
                                    ScreenFinder.Open(target, term);
                            });
                        }
                    }
                });
            }
        }

        private void OpenEntry(Entry item)
        {
            if (!item.Allowed) { RefreshCards(); return; }
            recent.Remove(item);
            recent.Insert(0, item);
            if (recent.Count > 12) recent.RemoveAt(12);
            history.Remove(item.Name);
            history.Insert(0, item.Name);
            if (history.Count > 12) history.RemoveAt(12);
            Preferences(true);
            item.Open(item.Source, EventArgs.Empty);
            if (!IsDisposed && Visible) RefreshCards();
        }

        private void RefreshCards()
        {
            if (IsDisposed) return;
            var matches = Matches().ToList();
            grid.SuspendLayout();
            grid.AutoScrollPosition = Point.Empty;
            foreach (Entry item in entries)
            {
                item.Card.Visible = matches.Contains(item);
                item.Pin.Text = item.Favorite ? "★" : "☆";
                item.Pin.ForeColor = WorkspaceStyle.Accent;
                item.Pin.AccessibleName = (item.Favorite ? "Unpin " : "Pin ") + item.Name;
            }
            for (int i = 0; i < matches.Count; i++)
            {
                grid.Controls.SetChildIndex(matches[i].Card, i);
                matches[i].Card.TabIndex = i;
            }
            grid.ResumeLayout(true);
            summary.Text = matches.Count > 0 ? "Search modules   ·   Ctrl+K from either home   ·   Enter opens first result" :
                search.TextLength > 0 ? "No matches. Press Esc to clear search." :
                mode == 1 ? "Select a star in All modules to save a favorite." :
                mode == 2 ? "Modules opened here will appear in Recent." : "No available modules. Check Classic home.";
            ApplyPalette();
        }

        private void Arrange()
        {
            int w = ClientSize.Width, h = ClientSize.Height;
            if (w < 1 || h < 1) return;
            int pad = Math.Max(16, (w - 1160) / 2);
            int width = Math.Max(1, w - pad * 2);
            int unit = Math.Max(40, search.Height + 12);
            header.SetBounds(0, 0, w, unit + 28);
            menu.SetBounds(pad, 14, 110, unit);
            logo.Visible = width >= 600;
            logo.SetBounds(pad + 126, 0, 176, header.Height);
            identity.SetBounds(pad + 310, 0, Math.Max(0, width - 596), header.Height);
            classic.SetBounds(w - pad - 270, 14, 150, unit);
            exit.SetBounds(w - pad - 110, 14, 110, unit);
            int y = header.Height + 16;
            title.SetBounds(pad, y, Math.Max(1, width - 260), unit + 10);
            findScreen.SetBounds(w - pad - 252, y + 5, 252, unit);
            y += unit + 14;
            LayoutInsights(pad, width, y, unit);
            y += unit + 6;
            summary.SetBounds(pad, y, width, unit);
            y += unit;
            int filterWidth = Math.Min(136, width / 3);
            if (width < 760)
            {
                search.SetBounds(pad, y, width, unit);
                y += unit + 8;
            }
            else search.SetBounds(pad, y + 4, width - 436, unit);
            for (int i = 0; i < 3; i++)
                filters[i].SetBounds(w - pad - (3 - i) * filterWidth, y, filterWidth - 4, unit);
            y += unit + 20;
            grid.SetBounds(pad, y, width, Math.Max(1, h - y - 12));
            int columns = Math.Max(1, Math.Min(4, width / Math.Max(244, unit * 5)));
            grid.SuspendLayout();
            foreach (var entry in entries)
                entry.Card.Size = new Size(Math.Max(100, (width - SystemInformation.VerticalScrollBarWidth) / columns - 14), unit * 2 + 22);
            grid.ResumeLayout(true);
        }
    }
}
