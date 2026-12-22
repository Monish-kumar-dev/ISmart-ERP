using System;
using System.Drawing;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Windows.Forms;
using C1FlexGrid = C1.Win.C1FlexGrid.C1FlexGrid;

namespace SWOT_MFG
{
    // Shared visual rules only. Never replace validation tags, event handlers or business values.
    internal static class ErpTheme
    {
        private static readonly ConditionalWeakTable<Control, object> Styled =
            new ConditionalWeakTable<Control, object>();
        private static readonly Color Line = Color.FromArgb(203, 215, 226);
        private static readonly Color Selected = Color.FromArgb(205, 239, 232);

        internal static void Install()
        {
            Application.Idle += delegate
            {
                if (SystemInformation.HighContrast) return;
                var active = Form.ActiveForm;
                if (active != null) Apply(active);
            };
        }

        internal static void Apply(Form form)
        {
            if (form.IsDisposed || form.Disposing || !form.Visible || SystemInformation.HighContrast ||
                form.GetType().Assembly != typeof(ErpTheme).Assembly || form is FrmLoginNew ||
                form is frmMain || form is FrmHomeScreen || form is GridExplorer || form is ScreenFinder) return;
            object existing;
            if (Styled.TryGetValue(form, out existing)) return;
            // Ribbon containers retain their own artwork. Their embedded forms are themed by Track.
            if (form.Controls.OfType<ScreenNavigation>().Any())
            {
                Styled.Add(form, new object());
                return;
            }
            Visit(form);
        }

        private static bool Neutral(Color c)
        {
            return c.IsSystemColor && (c == SystemColors.Control || c == SystemColors.Window) ||
                c.ToArgb() == Color.White.ToArgb() || c.ToArgb() == Color.FromArgb(240, 238, 239).ToArgb() ||
                c.ToArgb() == Color.FromArgb(228, 238, 250).ToArgb();
        }

        private static void Visit(Control c)
        {
            object existing;
            if (c.IsDisposed || c.Disposing || Styled.TryGetValue(c, out existing)) return;
            Styled.Add(c, new object());
            var grid = c as DataGridView;
            var flex = c as C1FlexGrid;
            var button = c as Button;
            if (grid != null) { StyleGrid(grid); return; }
            if (flex != null)
            {
                flex.Styles.Fixed.BackColor = WorkspaceStyle.Ink;
                flex.Styles.Fixed.ForeColor = Color.White;
                flex.Styles.Highlight.BackColor = Selected;
                flex.Styles.Highlight.ForeColor = WorkspaceStyle.Ink;
                return;
            }
            if (button != null) { StyleButton(button); return; }
            if (c is Label && !(c is LinkLabel))
            {
                if (Neutral(c.BackColor) && c.BackgroundImage == null && c.ForeColor == SystemColors.ControlText)
                    c.ForeColor = WorkspaceStyle.Ink;
                return;
            }
            if (!(c is Form || c is GroupBox || c is Panel || c is TabControl ||
                c is SplitContainer || c is UserControl)) return;
            if ((c is Form || c is TabPage) && Neutral(c.BackColor) && c.BackgroundImage == null)
                c.BackColor = WorkspaceStyle.Paper;
            if (c is GroupBox && c.ForeColor == SystemColors.ControlText && Neutral(c.BackColor))
                c.ForeColor = WorkspaceStyle.Ink;
            c.ControlAdded += delegate(object sender, ControlEventArgs e)
            {
                if (!(e.Control is Form)) Visit(e.Control);
            };
            foreach (Control child in c.Controls)
                if (!(child is Form)) Visit(child);
        }

        internal static void StyleGrid(DataGridView grid)
        {
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = WorkspaceStyle.Ink;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = WorkspaceStyle.Accent;
            grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.White;
            grid.RowHeadersDefaultCellStyle.BackColor = WorkspaceStyle.Paper;
            grid.RowHeadersDefaultCellStyle.ForeColor = WorkspaceStyle.Ink;
            grid.GridColor = Line;
            grid.BackgroundColor = Color.White;
            grid.DefaultCellStyle.SelectionBackColor = Selected;
            grid.DefaultCellStyle.SelectionForeColor = WorkspaceStyle.Ink;
        }

        private static void StyleButton(Button b)
        {
            if (b.Image != null || b.ImageList != null || String.IsNullOrWhiteSpace(b.Text) ||
                b.Width < 48 || !Neutral(b.BackColor)) return;
            string action = b.Text.Replace("&", "").Trim().ToLowerInvariant();
            bool primary = new[] { "submit", "save", "update", "approve", "process", "generate", "add", "apply" }.Contains(action);
            bool danger = action == "delete" || action == "reject";
            // Keep image-only and custom graphical buttons intact.
            if (b.BackgroundImage != null && !primary && !danger && b.ForeColor.ToArgb() != Color.White.ToArgb()) return;
            b.BackgroundImage = null;
            b.UseVisualStyleBackColor = false;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = primary ? 0 : 1;
            b.FlatAppearance.BorderColor = danger ? Color.LightCoral : Line;
            b.BackColor = primary ? WorkspaceStyle.Accent : Color.White;
            b.ForeColor = primary ? Color.White : danger ? Color.Firebrick : WorkspaceStyle.Ink;
            b.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(0, 83, 79) :
                danger ? Color.MistyRose : Selected;
            b.FlatAppearance.MouseDownBackColor = primary ? WorkspaceStyle.Ink :
                danger ? Color.LightPink : Color.FromArgb(180, 222, 216);
            b.Cursor = Cursors.Hand;
            // Draw an action mark only when the existing caption leaves enough free space.
            if (primary || danger || action == "cancel" || action == "close")
                b.Paint += PaintMark;
        }

        private static void PaintMark(object sender, PaintEventArgs e)
        {
            var b = (Button)sender;
            if (b.TextAlign != ContentAlignment.MiddleCenter || !b.Enabled ||
                b.Width - TextRenderer.MeasureText(b.Text, b.Font).Width < 40 || b.Height < 22) return;
            int y = b.ClientSize.Height / 2;
            string action = b.Text.Replace("&", "").Trim().ToLowerInvariant();
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using (var pen = new Pen(b.ForeColor, 1.7f))
            {
                if (action == "cancel" || action == "close" || action == "delete" || action == "reject")
                {
                    e.Graphics.DrawLine(pen, 7, y - 4, 15, y + 4);
                    e.Graphics.DrawLine(pen, 7, y + 4, 15, y - 4);
                }
                else if (action == "add")
                {
                    e.Graphics.DrawLine(pen, 6, y, 16, y);
                    e.Graphics.DrawLine(pen, 11, y - 5, 11, y + 5);
                }
                else e.Graphics.DrawLines(pen, new[] { new Point(6, y), new Point(10, y + 4), new Point(16, y - 4) });
            }
        }
    }
}
