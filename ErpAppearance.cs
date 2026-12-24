// ISmart V9. Visual treatment only. Framework 4.0, no additional packages.
// Set ISMART_THEME=Classic before starting the EXE for the original appearance.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Reflection;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Windows.Forms;

namespace SWOT_MFG
{
    internal sealed class ErpAppearance : IMessageFilter
    {
        private static readonly Color Navy = Color.FromArgb(17, 35, 59);
        private static readonly Color Ink = Color.FromArgb(28, 47, 70);
        private static readonly Color Paper = Color.FromArgb(241, 245, 249);
        private static readonly Color Line = Color.FromArgb(208, 220, 232);
        private static readonly Color Stripe = Color.FromArgb(246, 249, 252);
        private static readonly Color Danger = Color.FromArgb(169, 42, 65);
        private static readonly Color Legacy = Color.FromArgb(228, 238, 250);
        private readonly Color accent, tint, hover;
        private readonly HashSet<string> excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly ConditionalWeakTable<Control, object> seen = new ConditionalWeakTable<Control, object>();
        private readonly object marker = new object();
        [ThreadStatic] private static ErpAppearance installed;
        private bool applying;
        private int nextCheck;

        private ErpAppearance(string name)
        {
            accent = name == "BLUE" ? Color.FromArgb(36, 88, 182) :
                name == "VIOLET" ? Color.FromArgb(105, 63, 177) : Color.FromArgb(0, 111, 99);
            tint = Mix(Color.White, accent, 12);
            hover = Mix(accent, Navy, 28);
            foreach (string id in (Environment.GetEnvironmentVariable("ISMART_THEME_SKIP") ?? "").Split(',', ';'))
                if (id.Trim().Length != 0) excluded.Add(id.Trim());
        }

        private static Color Mix(Color a, Color b, int amount)
        {
            int rest = 100 - amount;
            return Color.FromArgb((a.R*rest+b.R*amount)/100, (a.G*rest+b.G*amount)/100, (a.B*rest+b.B*amount)/100);
        }

        internal static void Install()
        {
            if (installed != null || SystemInformation.HighContrast) return;
            string name = (Environment.GetEnvironmentVariable("ISMART_THEME") ?? "Teal").Trim().ToUpperInvariant();
            if (name == "CLASSIC" || name == "OFF") return;
            installed = new ErpAppearance(name);
            Application.AddMessageFilter(installed);
            Application.Idle += installed.Idle;
            Application.ThreadExit += installed.Stop;
        }

        private void Stop(object sender, EventArgs e)
        {
            Application.Idle -= Idle;
            Application.ThreadExit -= Stop;
            Application.RemoveMessageFilter(this);
            installed = null;
        }

        // Discover modeless and MDI forms after their Load handlers. The message
        // filter also covers modal loops and controls created after initial load.
        private void Idle(object sender, EventArgs e)
        {
            int now = Environment.TickCount;
            if (applying || (nextCheck != 0 && unchecked(now - nextCheck) < 0)) return;
            nextCheck = unchecked(now + 350);
            try
            {
                for (int i = 0; i < Application.OpenForms.Count; i++)
                {
                    Form f = Application.OpenForms[i];
                    if (f != null && f.IsHandleCreated && !f.InvokeRequired && f.Visible) Discover(f);
                }
            }
            catch (Exception ex) { Report(ex); }
        }

        public bool PreFilterMessage(ref Message m)
        {
            // Observe only queued WM_PAINT. Never consume or modify any message.
            if (!applying && m.Msg == 0x000F && m.HWnd != IntPtr.Zero)
            {
                try { Discover(Control.FromHandle(m.HWnd)); }
                catch (Exception ex) { Report(ex); }
            }
            return false;
        }

        private bool Allowed(Form f)
        {
            return f != null && !f.IsDisposed && !f.Disposing &&
                f.GetType().Assembly == typeof(ErpAppearance).Assembly &&
                !excluded.Contains(f.GetType().Name) && !excluded.Contains(f.GetType().FullName) &&
                !excluded.Contains(f.Name);
        }

        private void Discover(Control c)
        {
            object ignored;
            if (c == null || c.IsDisposed || c.Disposing || seen.TryGetValue(c, out ignored)) return;
            applying = true;
            try
            {
                Form f = c.FindForm();
                if (f == null) return;
                if (!Allowed(f) || SystemInformation.HighContrast) { seen.Add(c, marker); return; }
                if (!seen.TryGetValue(f, out ignored)) Visit(f);
                if (seen.TryGetValue(c, out ignored)) return;
                // Do not reach into embedded report viewers, grid cell editors or
                // other vendor-owned composite controls via a later paint message.
                for (Control parent = c.Parent; parent != null && parent != f; parent = parent.Parent)
                    if (Opaque(parent)) { seen.Add(c, marker); return; }
                Visit(c);
            }
            finally { applying = false; }
        }

        private static bool Opaque(Control c)
        {
            Assembly assembly = c.GetType().Assembly;
            return c is DataGridView || c is ToolStrip || c is WebBrowser || c is AxHost ||
                (assembly != typeof(Control).Assembly && assembly != typeof(ErpAppearance).Assembly);
        }

        private void Visit(Control c)
        {
            object ignored;
            if (c.IsDisposed || c.Disposing || seen.TryGetValue(c, out ignored)) return;
            seen.Add(c, marker);
            if (c is Form && !Allowed((Form)c)) return;
            try { Style(c); }
            catch (Exception ex) { Report(ex); }
            if (Opaque(c) || c is MdiClient) return;
            if (c is Form || c is UserControl || c is Panel || c is TabControl || c is GroupBox)
                c.ControlAdded += ChildAdded;
            if (!c.HasChildren) return;
            for (int i = 0; i < c.Controls.Count; i++)
            {
                Control child = c.Controls[i];
                if (!(child is Form)) Visit(child);
            }
        }

        private void ChildAdded(object sender, ControlEventArgs e)
        {
            Control child = e.Control;
            var host = (Control)sender;
            if (child == null || child is Form || !host.IsHandleCreated || host.Disposing || host.IsDisposed) return;
            try
            {
                // Wait for the caller to finish assigning the new control's properties.
                host.BeginInvoke(new MethodInvoker(delegate
                {
                    if (child.IsDisposed || child.Parent != host || applying) return;
                    try { Discover(child); } catch (Exception ex) { Report(ex); }
                }));
            }
            catch (InvalidOperationException ex) { Report(ex); }
        }

        private static void Report(Exception ex)
        {
            // Do not log control text, data, SQL or exception messages.
            Trace.WriteLine("ISmart appearance skipped a visual operation: " + ex.GetType().Name);
        }

        private static bool Neutral(Color c)
        {
            int rgb = c.ToArgb();
            return c.IsEmpty || rgb == Legacy.ToArgb() || rgb == SystemColors.Control.ToArgb() ||
                rgb == SystemColors.Window.ToArgb() || rgb == Color.White.ToArgb() ||
                rgb == Paper.ToArgb() || rgb == Color.FromArgb(240,238,239).ToArgb() ||
                rgb == Color.WhiteSmoke.ToArgb() || rgb == Color.Snow.ToArgb() || rgb == Stripe.ToArgb();
        }

        private static bool PlainText(Color c)
        {
            return c.IsEmpty || c.ToArgb() == Color.Black.ToArgb() || c.ToArgb() == SystemColors.ControlText.ToArgb() ||
                c.ToArgb() == SystemColors.WindowText.ToArgb() || c.ToArgb() == Ink.ToArgb();
        }

        private void Style(Control c)
        {
            if (c is DataGridView) { Grid((DataGridView)c); return; }
            if (c is ToolStrip) { Strip((ToolStrip)c); return; }
            if (c is Button) { Action((Button)c); return; }
            if (Opaque(c)) { ComponentOne(c); return; }
            if (c is Form)
            {
                if (c.BackgroundImage == null && Neutral(c.BackColor)) c.BackColor = Paper;
                if (c.BackgroundImage == null && Neutral(c.BackColor)) c.Paint += FormEdge;
                return;
            }
            if (c is TabControl)
            {
                var tabs = (TabControl)c;
                if (tabs.DrawMode == TabDrawMode.Normal && tabs.Appearance == TabAppearance.Normal)
                    new TabAccent(tabs, accent);
                return;
            }
            if (c is TabPage || c is GroupBox || c is Panel)
            {
                if (c.BackgroundImage != null) return;
                if (ModuleTile(c)) { c.Paint += PaintTile; return; }
                if (Neutral(c.BackColor)) c.BackColor = Color.White;
                return;
            }
            if (c is TextBoxBase || c is ComboBox || c is DateTimePicker || c is NumericUpDown)
            {
                if (c.Parent != null && !(c.Parent is DataGridView) && !(c.Parent is UpDownBase))
                {
                    c.Enter += FocusChanged;
                    c.Leave += FocusChanged;
                    HookFocus(c.Parent);
                }
                return;
            }
            if (c.GetType() == typeof(Label) && c.BackgroundImage == null)
            {
                if (Neutral(c.BackColor) && c.Parent != null && Neutral(c.Parent.BackColor) && c.Parent.BackgroundImage == null)
                    c.BackColor = Color.Transparent;
                if (PlainText(c.ForeColor) && c.Parent != null && Neutral(c.Parent.BackColor))
                    c.ForeColor = Ink;
            }
        }

        private void FormEdge(object sender, PaintEventArgs e)
        {
            Form form = (Form)sender;
            if (form.IsMdiContainer || SystemInformation.HighContrast || form.ClientSize.Width < 8) return;
            using (var line = new LinearGradientBrush(new Rectangle(0,0,form.ClientSize.Width,3),Navy,accent,0f))
                e.Graphics.FillRectangle(line,0,0,form.ClientSize.Width,3);
        }

        private static bool ModuleTile(Control panel)
        {
            // Main.cs reads tile BackColor in its own animation. Never change that value.
            return panel is Panel && panel.Parent != null &&
                String.Equals(panel.Parent.Name, "pnlMain", StringComparison.OrdinalIgnoreCase) &&
                panel.Width >= 70 && panel.Height >= 58 && panel.BackgroundImage == null &&
                !Neutral(panel.BackColor) && panel.BackColor.A == 255 &&
                !String.Equals(panel.Name, "pnlLogo", StringComparison.OrdinalIgnoreCase) &&
                panel.Controls.OfType<PictureBox>().Any() && panel.Controls.OfType<Label>().Any();
        }

        private void PaintTile(object sender, PaintEventArgs e)
        {
            Control c = (Control)sender;
            Rectangle r = c.ClientRectangle;
            if (r.Width < 8 || r.Height < 8 || SystemInformation.HighContrast) return;
            Color baseColor = c.BackColor;
            if (baseColor.A != 255) return;
            Color start = Mix(Navy, baseColor, 35);
            Color end = Mix(accent, baseColor, 20);
            if (c.ForeColor.GetBrightness() < .5f) { start = Color.White; end = tint; }
            using (var fill = new LinearGradientBrush(r, start, end, 35f))
            using (var edge = new Pen(Color.FromArgb(65,Color.White)))
            {
                e.Graphics.FillRectangle(fill,r);
                e.Graphics.DrawRectangle(edge,0,0,r.Width-1,r.Height-1);
            }
        }

        private readonly ConditionalWeakTable<Control,object> focusParents = new ConditionalWeakTable<Control,object>();
        private void HookFocus(Control parent)
        {
            object value;
            if (focusParents.TryGetValue(parent,out value)) return;
            focusParents.Add(parent,marker);
            parent.Paint += PaintFocus;
        }

        private static void FocusChanged(object sender, EventArgs e)
        {
            Control c = (Control)sender;
            if (c.Parent != null && !c.Parent.IsDisposed) c.Parent.Invalidate(Rectangle.Inflate(c.Bounds,3,3));
        }

        private void PaintFocus(object sender, PaintEventArgs e)
        {
            Control parent = (Control)sender;
            if (!parent.ContainsFocus || SystemInformation.HighContrast) return;
            foreach (Control c in parent.Controls)
            {
                if (!(c is TextBoxBase || c is ComboBox || c is DateTimePicker || c is NumericUpDown) ||
                    !c.ContainsFocus || !c.Visible || !c.Enabled) continue;
                var r = Rectangle.Inflate(c.Bounds,1,1);
                if (r.Width < 3 || r.Height < 3) return;
                using (var line = new Pen(accent))
                    e.Graphics.DrawRectangle(line,r.Left,r.Top,r.Width-1,r.Height-1);
                return;
            }
        }

        private void Action(Button b)
        {
            if (b.FlatStyle == FlatStyle.System || b.GetType() != typeof(Button) ||
                !Neutral(b.BackColor) || b.DataBindings.Count != 0) return;
            string label = b.Text.Replace("&","").Trim().ToLowerInvariant();
            bool imageOnly = label.Length == 0;
            bool legacy = b.BackgroundImage != null && !imageOnly && b.Image == null && b.ImageList == null &&
                b.BackgroundImageLayout == ImageLayout.Stretch && b.ForeColor.ToArgb() == Color.White.ToArgb();
            if (b.BackgroundImage != null && !legacy) return;
            if (imageOnly && b.Image == null && b.ImageList == null) return;
            if (!legacy && !PlainText(b.ForeColor) && !imageOnly) return;
            bool positive = label == "ok" || label == "submit" || label == "login" || label == "sign in" ||
                label == "save" || label == "update" || label == "process" || label == "generate" ||
                label == "confirm" || label == "approve" || label == "get" || label == "apply";
            bool danger = label == "delete" || label == "remove" || label == "reject";
            if (legacy) b.BackgroundImage = null; // Leave shared resource images undisposed.
            b.FlatStyle = FlatStyle.Flat;
            b.UseVisualStyleBackColor = false;
            b.BackColor = positive ? accent : Color.White;
            b.ForeColor = positive ? Color.White : danger ? Danger : Ink;
            b.FlatAppearance.BorderSize = b.Width < 32 || b.Height < 24 ? 0 : 1;
            b.FlatAppearance.BorderColor = positive ? accent : danger ? Mix(Color.White,Danger,40) : Line;
            b.FlatAppearance.MouseOverBackColor = positive ? hover : danger ? Mix(Color.White,Danger,10) : tint;
            b.FlatAppearance.MouseDownBackColor = positive ? Navy : danger ? Mix(Color.White,Danger,18) : Mix(Color.White,accent,22);
        }

        private void Grid(DataGridView g)
        {
            if (g.GetType().Assembly != typeof(Control).Assembly &&
                g.GetType().Assembly != typeof(ErpAppearance).Assembly) return;
            var header = g.ColumnHeadersDefaultCellStyle;
            if (!Neutral(header.BackColor) && header.BackColor.ToArgb() != Color.FromArgb(201,218,236).ToArgb() &&
                header.BackColor.ToArgb() != SystemColors.ControlDark.ToArgb()) return;
            g.EnableHeadersVisualStyles = false;
            header.BackColor = header.SelectionBackColor = Navy;
            header.ForeColor = header.SelectionForeColor = Color.White;
            var side = g.RowHeadersDefaultCellStyle;
            if (Neutral(side.BackColor) || side.BackColor.ToArgb() == Color.FromArgb(201,218,236).ToArgb())
            {
                side.BackColor = Paper; side.ForeColor = Ink;
                side.SelectionBackColor = accent; side.SelectionForeColor = Color.White;
            }
            if (Neutral(g.BackgroundColor) || g.BackgroundColor == SystemColors.AppWorkspace)
                g.BackgroundColor = Color.White;
            g.GridColor = Line;
            var cell = g.DefaultCellStyle;
            if (Neutral(cell.BackColor) && PlainText(cell.ForeColor))
            {
                cell.SelectionBackColor = tint;
                cell.SelectionForeColor = Ink;
                if (g.RowsDefaultCellStyle.BackColor.IsEmpty && g.AlternatingRowsDefaultCellStyle.BackColor.IsEmpty)
                    g.AlternatingRowsDefaultCellStyle.BackColor = Stripe;
            }
            // No iteration over rows or cells. Existing per-cell validation colors take precedence.
        }

        private sealed class MenuColors : ProfessionalColorTable
        {
            private readonly ErpAppearance ui;
            internal MenuColors(ErpAppearance owner) { ui = owner; }
            public override Color ToolStripGradientBegin { get { return Color.White; } }
            public override Color ToolStripGradientMiddle { get { return Color.White; } }
            public override Color ToolStripGradientEnd { get { return Paper; } }
            public override Color MenuStripGradientBegin { get { return Color.White; } }
            public override Color MenuStripGradientEnd { get { return Paper; } }
            public override Color StatusStripGradientBegin { get { return Paper; } }
            public override Color StatusStripGradientEnd { get { return Paper; } }
            public override Color ImageMarginGradientBegin { get { return Paper; } }
            public override Color ImageMarginGradientMiddle { get { return Paper; } }
            public override Color ImageMarginGradientEnd { get { return Paper; } }
            public override Color ButtonSelectedHighlight { get { return ui.tint; } }
            public override Color ButtonSelectedGradientBegin { get { return ui.tint; } }
            public override Color ButtonSelectedGradientMiddle { get { return ui.tint; } }
            public override Color ButtonSelectedGradientEnd { get { return ui.tint; } }
            public override Color ButtonSelectedBorder { get { return ui.accent; } }
            public override Color MenuItemSelected { get { return ui.tint; } }
            public override Color MenuItemSelectedGradientBegin { get { return ui.tint; } }
            public override Color MenuItemSelectedGradientEnd { get { return ui.tint; } }
            public override Color MenuItemBorder { get { return ui.accent; } }
            public override Color MenuBorder { get { return Line; } }
        }

        private void Strip(ToolStrip strip)
        {
            if (strip.RenderMode == ToolStripRenderMode.Custom || strip.BackgroundImage != null ||
                !Neutral(strip.BackColor) || !PlainText(strip.ForeColor)) return;
            strip.Renderer = new ToolStripProfessionalRenderer(new MenuColors(this)) { RoundedEdges = false };
        }

        // Work with the already installed C1 build. No vendor DLL is loaded by the theme.
        private static object Property(object owner, string name)
        {
            if (owner == null) return null;
            PropertyInfo property = owner.GetType().GetProperty(name);
            return property == null || !property.CanRead ? null : property.GetValue(owner,null);
        }

        private static void SetColor(object style, string name, Color color)
        {
            if (style == null) return;
            var p = style.GetType().GetProperty(name);
            if (p != null && p.CanWrite && p.PropertyType == typeof(Color)) p.SetValue(style,color,null);
        }

        private void ComponentOne(Control c)
        {
            string type = c.GetType().FullName;
            if (type == "C1.Win.C1FlexGrid.C1FlexGrid")
            {
                object styles = Property(c,"Styles");
                object fixedCells = Property(styles,"Fixed");
                object highlight = Property(styles,"Highlight");
                SetColor(fixedCells,"ForeColor",Color.White);
                SetColor(fixedCells,"BackColor",Navy);
                SetColor(highlight,"ForeColor",Ink);
                SetColor(highlight,"BackColor",tint);
            }
            else if (type == "C1.Win.C1Ribbon.C1Ribbon")
            {
                var style = c.GetType().GetProperty("VisualStyle");
                if (style == null || !style.CanRead || !style.CanWrite || !style.PropertyType.IsEnum) return;
                if (Convert.ToString(style.GetValue(c,null)) != "Office2010Blue") return;
                foreach (string name in new[] { "Office2013White", "Office2013LightGray", "Office2010Silver" })
                    if (Enum.IsDefined(style.PropertyType,name))
                    {
                        style.SetValue(c,Enum.Parse(style.PropertyType,name),null);
                        break;
                    }
            }
        }

        // Preserve native tab sizing, keyboard navigation, image lists and owner-draw handlers.
        private sealed class TabAccent : NativeWindow
        {
            private readonly TabControl tabs;
            private readonly Color color;

            internal TabAccent(TabControl owner, Color accentColor)
            {
                tabs = owner; color = accentColor;
                tabs.HandleCreated += Attach;
                tabs.HandleDestroyed += Detach;
                if (tabs.IsHandleCreated) Attach(tabs,EventArgs.Empty);
            }
            private void Attach(object sender, EventArgs e)
            {
                if (Handle == IntPtr.Zero && tabs.IsHandleCreated) AssignHandle(tabs.Handle);
            }
            private void Detach(object sender, EventArgs e)
            {
                if (Handle != IntPtr.Zero) ReleaseHandle();
            }
            protected override void WndProc(ref Message m)
            {
                bool painting = m.Msg == 0x000F;
                base.WndProc(ref m);
                if (!painting || Handle == IntPtr.Zero || tabs.IsDisposed || !tabs.IsHandleCreated ||
                    tabs.SelectedIndex < 0 || tabs.DrawMode != TabDrawMode.Normal ||
                    tabs.Alignment != TabAlignment.Top || tabs.RightToLeftLayout || SystemInformation.HighContrast) return;
                try
                {
                    Rectangle r = tabs.GetTabRect(tabs.SelectedIndex);
                    if (r.Width < 12 || r.Right > tabs.ClientSize.Width || r.X < 0) return;
                    using (var g = tabs.CreateGraphics())
                    using (var brush = new SolidBrush(color))
                        g.FillRectangle(brush,r.Left+4,r.Top+1,r.Width-8,2);
                }
                catch (Exception ex) { Report(ex); }
            }
        }
    }
}
