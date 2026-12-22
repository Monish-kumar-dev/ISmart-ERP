using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace SWOT_MFG
{
    // Floats above fixed-size ERP forms without moving their controls.
    internal sealed class ModuleDrawer : Panel
    {
        private readonly Form host;
        private readonly TextBox filter = new TextBox();
        private readonly ListBox list = new ListBox();
        private readonly List<ScreenChoice> options = new List<ScreenChoice>();
        private readonly Label heading = WorkspaceStyle.Caption("Navigation", 15, Color.White);
        private readonly Button dismiss = new Button();
        private readonly Button[] modes = new Button[3];
        private int mode;

        internal static void Toggle(Form owner)
        {
            var existing = owner.Controls.OfType<ModuleDrawer>().FirstOrDefault();
            if (existing != null) { existing.Dispose(); return; }
            var drawer = new ModuleDrawer(owner);
            owner.Controls.Add(drawer);
            drawer.BringToFront();
            drawer.filter.Focus();
        }

        private ModuleDrawer(Form owner)
        {
            host = owner;
            DoubleBuffered = true;
            Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            BackColor = WorkspaceStyle.Ink;
            Width = Math.Min(380, owner.ClientSize.Width);
            Height = owner.ClientSize.Height;
            heading.SetBounds(18, 10, Width - 85, 40);
            WorkspaceStyle.Style(dismiss, "×", true);
            dismiss.AccessibleName = "Close navigation";
            dismiss.SetBounds(Width - 54, 12, 38, 34);
            dismiss.Click += delegate { Dispose(); };
            filter.Font = WorkspaceStyle.Face(12, false);
            filter.SetBounds(16, 64, Width - 32, 32);
            filter.AccessibleName = "Filter navigation";
            filter.TextChanged += delegate { FilterItems(); };
            Controls.AddRange(new Control[] { filter, heading, dismiss, list });
            string[] labels = { "Modules", "Screens", "Open tabs" };
            for (int i = 0; i < modes.Length; i++)
            {
                int number = i;
                var button = modes[i] = new Button();
                WorkspaceStyle.Style(button, labels[i], false);
                int w = (Width - 32) / 3;
                button.SetBounds(16 + i * w, 110, w - 3, 37);
                button.Click += delegate { LoadMode(number); };
                Controls.Add(button);
            }
            list.SetBounds(16, 162, Width - 32, Math.Max(60, Height - 182));
            list.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            list.ForeColor = Color.White;
            list.BackColor = WorkspaceStyle.Ink;
            list.Font = WorkspaceStyle.Face(11, false);
            list.BorderStyle = BorderStyle.None;
            list.IntegralHeight = false;
            list.DrawMode = DrawMode.OwnerDrawFixed;
            list.ItemHeight = Math.Max(46, list.Font.Height * 2 + 8);
            list.DrawItem += DrawRow;
            list.MouseClick += delegate(object sender, MouseEventArgs e)
            {
                if (e.Button == MouseButtons.Left && list.IndexFromPoint(e.Location) >= 0) Launch();
            };
            LoadMode(owner.Controls.OfType<ScreenNavigation>().Any() ? 1 : 0);
        }

        private void LoadMode(int number)
        {
            mode = number;
            for (int i = 0; i < modes.Length; i++)
            {
                modes[i].BackColor = i == mode ? WorkspaceStyle.Accent : WorkspaceStyle.Ink;
                modes[i].ForeColor = Color.White;
                modes[i].FlatAppearance.MouseOverBackColor = Color.FromArgb(36, 78, 97);
            }
            options.Clear();
            var windows = Application.OpenForms.Cast<Form>().Where(f => f.Visible && f.Enabled).ToArray();
            var bars = windows.SelectMany(f => f.Controls.OfType<ScreenNavigation>())
                .OrderByDescending(b => b.FindForm() == host).ToArray();
            if (mode == 0)
            {
                foreach (var item in bars.GroupBy(b => b.Module))
                {
                    var bar = item.First();
                    options.Add(new ScreenChoice { Label = item.Key, Select = delegate { bar.FocusModule(); } });
                }
                foreach (var home in windows.SelectMany(f => f.Controls.OfType<ModuleWorkspace>()))
                    home.CollectModules(options, bars.Select(b => b.Module).ToList());
            }
            else foreach (var bar in bars)
            {
                if (mode == 1) bar.CollectCommands(options);
                else bar.CollectTabs(options);
            }
            filter.Clear();
            FilterItems();
            filter.Focus();
        }

        private void FilterItems()
        {
            list.BeginUpdate();
            list.Items.Clear();
            foreach (var item in options)
                if ((item.Label + " " + item.Keywords).IndexOf(filter.Text.Trim(), StringComparison.CurrentCultureIgnoreCase) >= 0)
                    list.Items.Add(item);
            if (list.Items.Count > 0) list.SelectedIndex = 0;
            heading.Text = list.Items.Count == 0 ? "No results" : "Navigation   /   " + list.Items.Count;
            list.EndUpdate();
        }

        private void DrawRow(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= list.Items.Count) return;
            bool selected = (e.State & DrawItemState.Selected) != 0;
            using (var brush = new SolidBrush(selected ? WorkspaceStyle.Accent : list.BackColor))
                e.Graphics.FillRectangle(brush, e.Bounds);
            var rect = Rectangle.Inflate(e.Bounds, -9, -2);
            string name = list.Items[e.Index].ToString().Replace("Open module   /   ", "").Replace("Open   /   ", "");
            var parts = name.Split(new[] { "   /   " }, StringSplitOptions.None);
            if (parts.Length > 1) name = parts.Last() + Environment.NewLine + String.Join("  /  ", parts.Take(parts.Length - 1));
            TextRenderer.DrawText(e.Graphics, name, list.Font, rect, Color.White,
                TextFormatFlags.Left | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            e.DrawFocusRectangle();
        }

        private void Launch()
        {
            var choice = list.SelectedItem as ScreenChoice;
            if (choice == null) return;
            string term = filter.Text.Trim();
            Dispose();
            choice.Select(term);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys key)
        {
            if (key == Keys.Escape) { Dispose(); return true; }
            if (key == Keys.Enter) { Launch(); return true; }
            if (filter.Focused && list.Items.Count > 0 && (key == Keys.Down || key == Keys.Up))
            {
                list.SelectedIndex = Math.Max(0, Math.Min(list.Items.Count - 1, list.SelectedIndex + (key == Keys.Down ? 1 : -1)));
                return true;
            }
            return base.ProcessCmdKey(ref msg, key);
        }
    }
}
