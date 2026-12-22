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
            if (args.Contains("--self-test")) { Ledger.Test(); return; }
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

    internal sealed class Desk : Form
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
            Text = "ISmart ERP   /   Offline demo";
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
            for (int i = 0; i < Ledger.Pages.Length; i++)
            {
                int page = i;
                string text = Ledger.Pages[i];
                var button = ActionButton(rail, collapsed ? text.Substring(0, 2) : "    " + text, 10, 120 + i * 50, width - 20, 43, () => OpenPage(page));
                button.TextAlign = collapsed ? ContentAlignment.MiddleCenter : ContentAlignment.MiddleLeft;
                button.AccessibleName = text; button.ForeColor = Color.White;
                button.FlatAppearance.MouseOverBackColor = Color.FromArgb(35, 75, 97);
                nav.Add(button);
            }
            var signout = ActionButton(rail, collapsed ? "Out" : "Sign out", 10, rail.Height - 64, width - 20, 40, delegate
            {
                if (MessageBox.Show(this, "Sign out and reset all demo entries?", "ISmart", MessageBoxButtons.YesNo) == DialogResult.Yes) Login();
            });
            signout.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            int x = width + 20, w = ClientSize.Width - width - 40;
            var find = ActionButton(this, "Search screens     Ctrl+K", x, 16, 225, 38, FindScreen);
            find.ForeColor = Accent;
            var theme = ActionButton(this, dark ? "Light mode" : "Dark mode", x + w - 126, 16, 126, 38, delegate { dark = !dark; Build(); });
            theme.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            var today = Caption(this, data.Today.ToString("ddd, dd MMM yyyy"), x + w - 300, 16, 169, 38, 14, Muted);
            today.Anchor = theme.Anchor;
            strip = Put(this, new FlowLayoutPanel { AutoScroll = true, WrapContents = false }, x, 66, w, 55);
            strip.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            body = Put(this, new Panel(), x, 124, w, ClientSize.Height - 140);
            body.Anchor = strip.Anchor | AnchorStyles.Bottom;
            ResumeLayout(true);
            body.SizeChanged += delegate { if (active == 0 && views.ContainsKey(0) && !views[0].IsDisposed && WindowState != FormWindowState.Minimized) Dashboard(); };
            foreach (int page in tabs.ToArray()) EnsureView(page);
            OpenPage(active);
        }

        private void EnsureView(int page)
        {
            if (views.ContainsKey(page)) return;
            var panel = new Panel { Size = body.ClientSize, Dock = DockStyle.Fill, AutoScroll = true, Visible = false, BackColor = Paper };
            body.Controls.Add(panel); views[page] = panel;
            if (page != 0) MakeTable(panel, page);
        }

        private void OpenPage(int page)
        {
            if (!tabs.Contains(page)) tabs.Add(page);
            active = page;
            EnsureView(page);
            foreach (var pair in views) pair.Value.Visible = pair.Key == page;
            views[page].BringToFront();
            if (page == 0) Dashboard();
            for (int i = 0; i < nav.Count; i++) nav[i].BackColor = i == active ? Jade : Navy;
            strip.SuspendLayout();
            ClearControls(strip);
            Button current = null;
            foreach (int id in tabs)
            {
                int target = id;
                var tab = ActionButton(strip, Ledger.Pages[id], 0, 0, 110, 34, () => OpenPage(target), id == active);
                tab.Margin = new Padding(0, 0, id == 0 ? 6 : 0, 0);
                if (id == active) current = tab;
                if (id == 0) continue;
                var close = ActionButton(strip, "×", 0, 0, 26, 34, () => ClosePage(target), id == active);
                close.Margin = new Padding(0, 0, 6, 0);
                close.AccessibleName = "Close " + Ledger.Pages[id];
            }
            strip.ResumeLayout(true);
            if (current != null) strip.ScrollControlIntoView(current);
        }

        private void ClosePage(int page)
        {
            if (page == 0) return;
            tabs.Remove(page);
            views[page].Dispose(); views.Remove(page); tables.Remove(page); filters.Remove(page); remembered.Remove(page);
            OpenPage(active == page ? tabs.Last() : active);
        }

        private string Amount(int page, decimal value)
        {
            return page <= 2 ? "₹" + value.ToString("N2", India) : value.ToString("0.##");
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
            var chart = Put(panel, new Panel { BackColor = Surface }, 0, y, width, 248);
            Caption(chart, "Daily totals", 16, 10, 180, 33, 17, Ink, true);
            for (int i = 1; i <= 3; i++)
            {
                int selected = i;
                ActionButton(chart, Ledger.Pages[i], width - 354 + (i - 1) * 113, 10, 106, 32,
                    delegate { chartPage = selected; Dashboard(); }, i == chartPage);
            }
            var values = Enumerable.Range(0, days).Select(i => data.Data[chartPage]
                .Where(r => r.Day == data.Today.AddDays(i + 1 - days)).Sum(r => r.Value)).ToArray();
            var detail = Caption(chart, "Select a bar for the day's total", 16, 207, width - 30, 32, 14, Muted);
            chart.Paint += delegate(object sender, PaintEventArgs e)
            {
                float step = (chart.Width - 36f) / values.Length;
                decimal max = Math.Max(1m, values.Max());
                using (var brush = new SolidBrush(Accent))
                using (var tint = new SolidBrush(Muted))
                using (var font = Face(12))
                {
                    for (int i = 0; i < values.Length; i++)
                    {
                        float h = (float)(values[i] / max) * 110;
                        float left = 18 + i * step;
                        e.Graphics.FillRectangle(brush, left + step * .12f, 177 - h, step * .76f, h);
                        if (values.Length == 7 || i % 5 == 0 || i == values.Length - 1)
                            e.Graphics.DrawString(data.Today.AddDays(i + 1 - values.Length).ToString("dd"), font, tint, left + step / 2 - 7, 182);
                    }
                }
            };
            chart.Cursor = Cursors.Hand;
            chart.MouseClick += delegate(object sender, MouseEventArgs e)
            {
                if (e.X < 18 || e.X >= chart.Width - 18 || e.Y < 50 || e.Y > 205) return;
                int index = (e.X - 18) * values.Length / (chart.Width - 36);
                detail.Text = data.Today.AddDays(index + 1 - days).ToString("dd MMM") + "    /    " +
                    Ledger.Pages[chartPage] + "    " + Amount(chartPage, values[index]) + (chartPage == 3 ? " units" : "");
            };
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

        private void FindScreen()
        {
            using (var box = Dialog("Find a screen", 302))
            {
                var query = Put(box, new TextBox { Font = Face(18) }, 20, 20, 414, 32);
                var list = Put(box, new ListBox { Font = Face(16), IntegralHeight = false }, 20, 62, 414, 160);
                string[] keys = { "dashboard charts overview", "invoice customer sales", "supplier purchase order po",
                    "production job units", "attendance employee hours" };
                Action filter = delegate
                {
                    list.Items.Clear();
                    for (int i = 0; i < keys.Length; i++)
                        if (keys[i].IndexOf(query.Text.Trim(), StringComparison.OrdinalIgnoreCase) >= 0) list.Items.Add(Ledger.Pages[i]);
                    if (list.Items.Count > 0) list.SelectedIndex = 0;
                };
                query.TextChanged += delegate { filter(); }; filter();
                query.KeyDown += delegate(object sender, KeyEventArgs e)
                {
                    if (e.KeyCode != Keys.Down && e.KeyCode != Keys.Up) return;
                    if (list.Items.Count > 0) list.SelectedIndex = Math.Max(0, Math.Min(list.Items.Count - 1, list.SelectedIndex + (e.KeyCode == Keys.Up ? -1 : 1)));
                    e.SuppressKeyPress = true;
                };
                Action select = delegate { if (list.SelectedItem != null) box.DialogResult = DialogResult.OK; };
                list.DoubleClick += delegate { select(); };
                box.AcceptButton = ActionButton(box, "Open screen", 274, 238, 160, 43, select, true);
                box.CancelButton = ActionButton(box, "Cancel", 20, 238, 135, 43, box.Close);
                if (box.ShowDialog(this) == DialogResult.OK) OpenPage(Array.IndexOf(Ledger.Pages, (string)list.SelectedItem));
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys key)
        {
            if (data != null)
            {
                if (key == (Keys.Control | Keys.K)) { FindScreen(); return true; }
                if (key == (Keys.Control | Keys.W)) { ClosePage(active); return true; }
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
