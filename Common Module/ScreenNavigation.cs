using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using RibbonButton = C1.Win.C1Ribbon.RibbonButton;
using RibbonTab = C1.Win.C1Ribbon.RibbonTab;

namespace SWOT_MFG
{
    internal sealed class ScreenChoice
    {
        internal string Label, Keywords;
        internal Action<string> Select;
        public override string ToString() { return Label; }
    }

    internal sealed class ScreenFinder : Form
    {
        private readonly TextBox query = new TextBox();
        private readonly ListBox results = new ListBox();
        private readonly List<ScreenChoice> choices = new List<ScreenChoice>();
        private readonly Label status = WorkspaceStyle.Caption("", 10, WorkspaceStyle.Muted);

        internal static void Open(Form owner, string term)
        {
            if (owner == null || owner.IsDisposed || !owner.Visible || !owner.Enabled) return;
            using (var dialog = new ScreenFinder(term))
            {
                if (dialog.ShowDialog(owner) != DialogResult.OK) return;
                var selected = dialog.results.SelectedItem as ScreenChoice;
                // Run only once the modal window has closed and owners are enabled.
                if (selected != null) selected.Select(dialog.query.Text.Trim());
            }
        }

        private ScreenFinder(string term)
        {
            Text = "ISmart  /  Global screen search";
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = MaximizeBox = false;
            ShowInTaskbar = false;
            BackColor = WorkspaceStyle.Paper;
            Font = WorkspaceStyle.Face(11, false);
            ClientSize = new Size(700, 460);
            MinimumSize = new Size(420, 320);
            var title = WorkspaceStyle.Caption("Find a screen", 17, WorkspaceStyle.Ink);
            title.SetBounds(20, 10, 320, 38);
            query.SetBounds(20, 58, 660, 34);
            query.AccessibleName = "Search by screen, module or menu name";
            query.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            results.SetBounds(20, 100, 660, 298);
            results.IntegralHeight = false;
            results.HorizontalScrollbar = true;
            results.Anchor = query.Anchor | AnchorStyles.Bottom;
            results.AccessibleName = "Matching screens";
            results.ForeColor = WorkspaceStyle.Ink;
            results.BorderStyle = BorderStyle.FixedSingle;
            results.DoubleClick += delegate { AcceptSelection(); };
            status.SetBounds(20, 405, 660, 44);
            status.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            Controls.AddRange(new Control[] { query, results, status, title });
            ModuleWorkspace.StyleUtility(this);
            var windows = Application.OpenForms.Cast<Form>().Where(f => f.Visible && f.Enabled).ToArray();
            var bars = windows.SelectMany(f => f.Controls.OfType<ScreenNavigation>()).ToList();
            foreach (var bar in bars) bar.CollectTabs(choices);
            foreach (var bar in bars) bar.CollectCommands(choices);
            foreach (var home in windows.SelectMany(f => f.Controls.OfType<ModuleWorkspace>()))
                home.CollectModules(choices, bars.Select(b => b.Module).ToList());
            query.Text = term;
            query.TextChanged += delegate { Filter(); };
            Filter();
            Shown += delegate { query.Focus(); query.SelectAll(); };
        }

        private void Filter()
        {
            var words = query.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            results.BeginUpdate();
            results.Items.Clear();
            foreach (var choice in choices)
            {
                string searchable = choice.Label + " " + choice.Keywords;
                if (words.All(w => searchable.IndexOf(w, StringComparison.CurrentCultureIgnoreCase) >= 0))
                    results.Items.Add(choice);
            }
            if (results.Items.Count > 0) results.SelectedIndex = 0;
            results.EndUpdate();
            status.Text = results.Items.Count == 0 ? "No matches. Try a shorter name or open a module first." :
                results.Items.Count + " results     /     ↑ ↓  Select      Enter  Open      Esc  Cancel";
        }

        private void AcceptSelection()
        {
            if (results.SelectedItem != null) DialogResult = DialogResult.OK;
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys key)
        {
            if (key == Keys.Escape) { DialogResult = DialogResult.Cancel; return true; }
            if (key == Keys.Enter) { AcceptSelection(); return true; }
            if ((key == Keys.Down || key == Keys.Up) && results.Items.Count > 0)
            {
                results.SelectedIndex = Math.Max(0, Math.Min(results.Items.Count - 1,
                    results.SelectedIndex + (key == Keys.Down ? 1 : -1)));
                return true;
            }
            return base.ProcessCmdKey(ref msg, key);
        }
    }

    internal sealed class ScreenNavigation : ToolStrip, IMessageFilter
    {
        private sealed class Command
        {
            internal RibbonButton Button;
            internal EventHandler Handler;
            internal object[] Parents;

            internal bool Available()
            {
                if (!Button.Visible || !Button.Enabled) return false;
                object child = Button;
                foreach (object node in Parents)
                {
                    var properties = TypeDescriptor.GetProperties(node);
                    foreach (string key in new[] { "Visible", "Enabled" })
                    {
                        var flag = properties[key];
                        if (flag != null && flag.PropertyType == typeof(bool) && !(bool)flag.GetValue(node)) return false;
                    }
                    // A removed button is not accessible even when its own Visible flag is true.
                    string collection = node is C1.Win.C1Ribbon.C1Ribbon ? "Tabs" :
                        node is RibbonTab ? "Groups" : "Items";
                    var property = properties[collection];
                    var members = property == null ? null : property.GetValue(node) as IEnumerable;
                    if (members == null || !members.Cast<object>().Any(x => ReferenceEquals(x, child))) return false;
                    child = node;
                }
                return true;
            }
        }

        private sealed class Page
        {
            internal Form Screen;
            internal ToolStripButton Tab;
        }

        private readonly Form window;
        private readonly ToolStripButton gridTools = new ToolStripButton("Grid tools");
        private readonly SplitterPanel surface;
        private readonly List<Page> pages = new List<Page>();
        private readonly List<Command> commands = new List<Command>();
        private bool switching;
        internal readonly string Module;

        internal ScreenNavigation(Form owner, SplitContainer split, string module)
        {
            window = owner;
            Module = module;
            surface = split.Panel2;
            Dock = DockStyle.Bottom;
            GripStyle = ToolStripGripStyle.Hidden;
            RenderMode = ToolStripRenderMode.System;
            BackColor = WorkspaceStyle.Paper;
            Font = WorkspaceStyle.Face(10, true);
            Padding = new Padding(5, 3, 5, 3);
            var menu = new ToolStripButton("☰  Menu");
            menu.ForeColor = WorkspaceStyle.Ink;
            menu.ToolTipText = "Navigation sidebar (Ctrl+Shift+M)";
            menu.Click += delegate { ModuleDrawer.Toggle(window); };
            Items.Add(menu);
            var find = new ToolStripButton("Search screens   Ctrl+K");
            find.ForeColor = WorkspaceStyle.Accent;
            find.Overflow = ToolStripItemOverflow.Never;
            find.Click += delegate { ScreenFinder.Open(window, ""); };
            Items.Add(find);
            gridTools.ToolTipText = "Filter, sort and export visible grid data (Ctrl+Shift+G)";
            gridTools.Click += delegate { GridExplorer.Choose(window, surface, gridTools); };
            Items.Add(gridTools);
            var close = new ToolStripButton("Close tab");
            close.Alignment = ToolStripItemAlignment.Right;
            close.Overflow = ToolStripItemOverflow.Never;
            close.Click += delegate { CloseCurrent(); };
            Items.Add(close);
            Items.Add(new ToolStripSeparator());
            owner.Controls.Add(this);
            // Dock above the existing status strip, outside Panel2.Controls.Clear().
            owner.Controls.SetChildIndex(this, owner.Controls.GetChildIndex(split) + 1);
            surface.ControlAdded += Added;
            foreach (var form in surface.Controls.OfType<Form>().ToArray()) Track(form);
            Application.AddMessageFilter(this);
        }

        internal void Add(RibbonButton button, EventHandler handler, params object[] parents)
        {
            commands.Add(new Command { Button = button, Handler = handler, Parents = parents });
        }

        internal void CollectCommands(List<ScreenChoice> choices)
        {
            foreach (var candidate in commands)
            {
                var command = candidate;
                if (!command.Available()) continue;
                string alias = Convert.ToString(command.Button.Tag);
                string caption = (command.Button.Text ?? "").Replace("&", "").Trim();
                if (caption.Length == 0) caption = alias;
                if (String.IsNullOrWhiteSpace(caption)) continue;
                var tab = command.Parents.OfType<RibbonTab>().FirstOrDefault();
                choices.Add(new ScreenChoice {
                    Label = Module + "   /   " + (tab == null ? "" : tab.Text + "   /   ") + caption,
                    Keywords = alias,
                    Select = delegate
                    {
                        if (!ActivateWindow() || !command.Available()) return;
                        command.Handler(command.Button, EventArgs.Empty);
                    }
                });
            }
        }

        internal void CollectTabs(List<ScreenChoice> choices)
        {
            foreach (var candidate in pages)
            {
                var page = candidate;
                if (page.Screen.IsDisposed) continue;
                choices.Add(new ScreenChoice { Label = "Open   /   " + Module + "   /   " + Caption(page.Screen),
                    Select = delegate { SwitchTo(page); } });
            }
        }

        internal void FocusModule() { ActivateWindow(); }

        private bool ActivateWindow()
        {
            if (IsDisposed || window.IsDisposed || !window.Visible || !window.Enabled) return false;
            if (window.WindowState == FormWindowState.Minimized) window.WindowState = FormWindowState.Normal;
            window.Activate();
            return !window.IsDisposed && window.Enabled && window.Visible;
        }

        private static string Caption(Form form)
        {
            return String.IsNullOrWhiteSpace(form.Text) ? form.Name : form.Text.Trim();
        }

        private void Added(object sender, ControlEventArgs e)
        {
            var form = e.Control as Form;
            if (form != null && !switching) Track(form);
        }

        private void Track(Form form)
        {
            var page = pages.FirstOrDefault(p => p.Screen == form);
            if (page == null)
            {
                page = new Page { Screen = form, Tab = new ToolStripButton() };
                pages.Add(page);
                page.Tab.Click += delegate { SwitchTo(page); };
                form.TextChanged += Rename;
                form.Shown += ThemeScreen;
                if (form.Visible) ErpTheme.Apply(form);
                form.Disposed += Removed;
                Items.Add(page.Tab);
                Rename(form, EventArgs.Empty);
            }
            Highlight(page);
        }

        private static void ThemeScreen(object sender, EventArgs e)
        {
            ErpTheme.Apply((Form)sender);
        }

        private void Rename(object sender, EventArgs e)
        {
            var page = pages.FirstOrDefault(p => p.Screen == sender);
            if (page == null) return;
            string text = Caption(page.Screen);
            page.Tab.Text = (text.Length > 26 ? text.Substring(0, 25) + "…" : text).Replace("&", "&&");
            page.Tab.ToolTipText = text;
        }

        private void Highlight(Page current)
        {
            foreach (var page in pages)
            {
                page.Tab.Checked = page == current;
                page.Tab.ForeColor = page == current ? WorkspaceStyle.Accent : WorkspaceStyle.Ink;
            }
        }

        private void CloseCurrent()
        {
            var page = pages.FirstOrDefault(p => p.Tab.Checked && p.Screen.Parent == surface);
            if (page == null || page.Screen.IsDisposed || switching) return;
            var form = page.Screen;
            // Several legacy handlers reuse a Form held in a field for the lifetime of the module.
            var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public |
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.DeclaredOnly;
            bool cached = window.GetType().GetFields(flags).Any(f => ReferenceEquals(f.GetValue(window), form));
            string prompt = cached ? "Remove this tab? The module keeps this screen in memory." :
                "Close this screen? Unsaved changes may be lost.";
            if (MessageBox.Show(window, prompt, Caption(form), MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            if (form.IsDisposed || form.Parent != surface) return;
            if (!cached)
            {
                // Respect FormClosing cancellation and let Disposed remove the tab.
                form.Close();
                return;
            }
            form.Hide();
            surface.Controls.Remove(form);
            form.Shown -= ThemeScreen;
            form.TextChanged -= Rename;
            form.Disposed -= Removed;
            Removed(form, EventArgs.Empty);
        }

        private void Removed(object sender, EventArgs e)
        {
            var page = pages.FirstOrDefault(p => p.Screen == sender);
            if (page == null) return;
            pages.Remove(page);
            Items.Remove(page.Tab);
            page.Tab.Dispose();
            if (pages.Count > 0 && window.IsHandleCreated && !window.Disposing && !IsDisposed)
                window.BeginInvoke((Action)delegate
                {
                    if (!IsDisposed && !window.Disposing && Form.ActiveForm == window &&
                        pages.Count > 0 && !surface.Controls.OfType<Form>().Any()) SwitchTo(pages.Last());
                });
        }

        private void SwitchTo(Page page)
        {
            var form = page.Screen;
            if (switching || !pages.Contains(page) || form.IsDisposed || !ActivateWindow()) return;
            if (form.Parent != null && form.Parent != surface) return;
            switching = true;
            surface.SuspendLayout();
            try
            {
                foreach (var old in surface.Controls.OfType<Form>().Where(f => f != form).ToArray())
                {
                    old.Hide();
                    surface.Controls.Remove(old);
                }
                if (form.Parent == null) surface.Controls.Add(form);
                form.Show();
                if (form.IsDisposed) return;
                form.BringToFront();
                form.Focus();
                Highlight(page);
            }
            finally
            {
                switching = false;
                surface.ResumeLayout(true);
            }
        }

        public bool PreFilterMessage(ref Message message)
        {
            if (message.Msg != 0x100 || Form.ActiveForm != window || !window.Enabled || !window.Visible) return false;
            Keys key = (Keys)message.WParam.ToInt32() | Control.ModifierKeys;
            if (key == (Keys.Control | Keys.Shift | Keys.M))
            {
                ModuleDrawer.Toggle(window);
                return true;
            }
            if (key == (Keys.Control | Keys.Shift | Keys.G))
            {
                GridExplorer.Choose(window, surface, gridTools);
                return true;
            }
            if (key == (Keys.Control | Keys.K) || key == (Keys.Control | Keys.Shift | Keys.F))
            {
                ScreenFinder.Open(window, "");
                return true;
            }
            if (pages.Count < 2 || (key != (Keys.Control | Keys.Tab) && key != (Keys.Control | Keys.Shift | Keys.Tab))) return false;
            int index = pages.FindIndex(p => p.Tab.Checked);
            int step = (key & Keys.Shift) == Keys.Shift ? -1 : 1;
            SwitchTo(pages[(index + step + pages.Count) % pages.Count]);
            return true;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                Application.RemoveMessageFilter(this);
                surface.ControlAdded -= Added;
                foreach (var page in pages.ToArray())
                {
                    page.Screen.Shown -= ThemeScreen;
                    page.Screen.TextChanged -= Rename;
                    page.Screen.Disposed -= Removed;
                    if (page.Screen.Parent == null && !page.Screen.IsDisposed) page.Screen.Dispose();
                }
                pages.Clear();
                commands.Clear();
            }
            base.Dispose(disposing);
        }
    }
}
