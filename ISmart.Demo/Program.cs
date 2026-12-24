using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.IO;
using System.Xml;
using System.Windows.Forms;

namespace ISmartDemo
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            if (args.Contains("--self-test")) { Ledger.Test(); Desk.TestWorkspace(); Desk.CheckSnapshot(); return; }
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
        private int palette;
        private Color Jade { get { return palette == 1 ? Color.FromArgb(36, 88, 182) :
            palette == 2 ? Color.FromArgb(105, 63, 177) : Color.FromArgb(0, 111, 99); } }
        private Color Paper { get { return dark ? Color.FromArgb(15, 25, 41) : Color.FromArgb(241, 245, 249); } }
        private Color Surface { get { return dark ? Color.FromArgb(29, 45, 66) : Color.White; } }
        private Color Ink { get { return dark ? Color.WhiteSmoke : Navy; } }
        private Color Muted { get { return dark ? Color.FromArgb(182, 201, 219) : Color.FromArgb(76, 97, 120); } }
        // All custom-painted surfaces derive their colors from the active palette.
        private static Color Blend(Color a, Color b, int percent)
        {
            int rest = 100 - percent;
            return Color.FromArgb((a.R * rest + b.R * percent) / 100,
                (a.G * rest + b.G * percent) / 100, (a.B * rest + b.B * percent) / 100);
        }
        private Color Deep { get { return Blend(Navy, Jade, 24); } }
        private Color RailHover { get { return Blend(Deep, Jade, 52); } }
        private Color Highlight { get { return Blend(Jade, Color.White, 68); } }
        private Color Accent { get { return dark ? Highlight : Jade; } }
        private Color Hover { get { return Blend(Surface, Accent, dark ? 14 : 10); } }
        private Color ChartSelection { get { return dark ? Blend(Accent, Color.White, 70) : Blend(Jade, Navy, 55); } }

        private sealed class MenuColors : ProfessionalColorTable
        {
            private readonly Desk app;
            internal MenuColors(Desk owner) { app = owner; }
            public override Color ToolStripDropDownBackground { get { return app.Surface; } }
            public override Color ImageMarginGradientBegin { get { return app.Surface; } }
            public override Color ImageMarginGradientMiddle { get { return app.Surface; } }
            public override Color ImageMarginGradientEnd { get { return app.Surface; } }
            public override Color MenuBorder { get { return app.Accent; } }
            public override Color MenuItemBorder { get { return app.Accent; } }
            public override Color MenuItemSelected { get { return app.Hover; } }
            public override Color CheckBackground { get { return app.Hover; } }
            public override Color CheckSelectedBackground { get { return app.Hover; } }
        }

        private ContextMenuStrip CreateThemeMenu()
        {
            var menu = new ContextMenuStrip { BackColor = Surface, ForeColor = Ink,
                Renderer = new ToolStripProfessionalRenderer(new MenuColors(this)) };
            menu.ItemAdded += delegate(object sender, ToolStripItemEventArgs e) { e.Item.ForeColor = Ink; };
            return menu;
        }

        private static readonly CultureInfo India = CultureInfo.GetCultureInfo("en-IN");
        private static Font Face(float size, bool bold = false)
        {
            return new Font("Segoe UI", size, bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Pixel);
        }

        internal Desk()
        {
            Text = "ISmart ERP   /   Offline demo V8.2";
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
            b.FlatAppearance.MouseOverBackColor = primary ? ControlPaint.Dark(Jade, .15f) : Hover;
            b.Click += delegate { action(); };
            return Put(parent, b, x, y, w, h);
        }

        private sealed class WelcomeArt : Panel
        {
            private readonly Timer frames = new Timer { Interval = 30 };
            private readonly System.Diagnostics.Stopwatch time = new System.Diagnostics.Stopwatch();
            private readonly Color tint;

            internal WelcomeArt(Color color)
            {
                tint = color;
                DoubleBuffered = true;
                if (!SystemInformation.IsMenuAnimationEnabled) return;
                frames.Tick += delegate {
                    if (time.ElapsedMilliseconds >= 1450) frames.Stop();
                    Invalidate();
                };
                time.Start();
                frames.Start();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                if (Width < 2 || Height < 2) return;
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var bg = new LinearGradientBrush(ClientRectangle, Navy, tint, 58f))
                    g.FillRectangle(bg, ClientRectangle);
                float t = time.IsRunning ? (float)Math.Min(1, time.ElapsedMilliseconds / 1450d) : 1f;
                float shift = (1 - t) * (1 - t) * 95;
                using (var line = new Pen(Color.FromArgb(76, Blend(tint, Color.White, 70)), 1.3f))
                    for (int i = 0; i < 22; i++)
                        g.DrawBezier(line, -10, 306 + i*6, 132, 420 - i*6 + shift, 197, 220 + i*11, 360, 280 + i*6);
                for (int i = 0; i < 3; i++)
                {
                    int y = 48 + i * 9 - (int)(shift * (3 - i) / 6);
                    using (var brush = new SolidBrush(Color.FromArgb(255 - i * 54, Blend(tint, Color.White, 82))))
                        g.FillPolygon(brush, new[] { new Point(32,y), new Point(49,y-7), new Point(66,y), new Point(49,y+7) });
                }
            }
            protected override void Dispose(bool disposing)
            {
                if (disposing) frames.Dispose();
                base.Dispose(disposing);
            }
        }

        private Button toolsButton;
        private const string DemoFilter = "ISmart demo snapshot (*.ismart)|*.ismart";

        private void ShowTools()
        {
            var menu = CreateThemeMenu();
            menu.Items.Add("Save demo snapshot…", null, delegate { SaveDemo(); });
            menu.Items.Add(new ToolStripSeparator());
            string[] colors = { "Teal", "Blue", "Violet" };
            for (int i = 0; i < colors.Length; i++)
            {
                int choice = i;
                var item = new ToolStripMenuItem(colors[i] + " accent") { Checked = palette == i };
                item.Click += delegate { palette = choice; Build(); };
                menu.Items.Add(item);
            }
            menu.Closed += delegate { if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(menu.Dispose)); };
            menu.Show(toolsButton, new Point(0, toolsButton.Height));
        }

        private static XmlDocument Snapshot(Ledger ledger, IDictionary<string,string> values, List<Part> items, List<Customer> clients, int color, bool night)
        {
            var doc = new XmlDocument();
            var root = doc.CreateElement("ISmartDemo");
            doc.AppendChild(root);
            root.SetAttribute("version", "8.2");
            root.SetAttribute("palette", XmlConvert.ToString(color));
            root.SetAttribute("dark", XmlConvert.ToString(night));
            foreach (var pair in values)
            {
                var unit = doc.CreateElement("unit");
                unit.SetAttribute("code", pair.Key);
                unit.InnerText = pair.Value;
                root.AppendChild(unit);
            }
            for (int i = 1; i <= 4; i++)
                foreach (var r in ledger.Data[i])
                {
                    var row = doc.CreateElement("row");
                    row.SetAttribute("page", XmlConvert.ToString(i));
                    row.SetAttribute("day", r.Day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    row.SetAttribute("value", XmlConvert.ToString(r.Value));
                    row.SetAttribute("status", r.Status);
                    row.InnerText = r.Name;
                    root.AppendChild(row);
                }
            WriteParts(root, items);
            foreach (var client in clients) root.AppendChild(client.Element(doc));
            return doc;
        }

        private static Ledger ReadSnapshot(Stream stream, IDictionary<string,string> values, List<Part> items, List<Customer> clients, out int color, out bool night)
        {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
                MaxCharactersInDocument = 8000000, IgnoreComments = true, IgnoreWhitespace = true };
            var ledger = new Ledger();
            for (int i = 1; i <= 4; i++) ledger.Data[i].Clear();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var reader = XmlReader.Create(stream, settings))
            {
                reader.MoveToContent();
                if (reader.Name != "ISmartDemo" || (reader["version"] != "7" && reader["version"] != "8" && reader["version"] != "8.2") || reader.IsEmptyElement)
                    throw new InvalidDataException("Choose an ISmart V7 or V8 demo snapshot.");
                color = XmlConvert.ToInt32(reader["palette"]);
                night = XmlConvert.ToBoolean(reader["dark"]);
                if (color < 0 || color > 2) throw new InvalidDataException("Unknown accent.");
                reader.ReadStartElement();
                while (reader.MoveToContent() == XmlNodeType.Element)
                {
                    if (reader.Name == "unit")
                    {
                        string key = (reader["code"] ?? "").Trim();
                        string value = reader.ReadElementContentAsString().Trim();
                        if (key.Length < 1 || key.Length > 50 || value.Length < 1 || value.Length > 150 ||
                            values.ContainsKey(key) || !names.Add(value)) throw new InvalidDataException("Invalid or duplicate unit.");
                        values.Add(key, value);
                    }
                    else if (reader.Name == "customer") ReadCustomer(reader,clients);
                    else if (reader.Name == "item") ReadPart(reader, items, values.Keys);
                    else if (reader.Name == "row")
                    {
                        int page = XmlConvert.ToInt32(reader["page"]);
                        DateTime day = DateTime.ParseExact(reader["day"], "yyyy-MM-dd", CultureInfo.InvariantCulture);
                        decimal amount = XmlConvert.ToDecimal(reader["value"]);
                        string status = reader["status"];
                        string name = reader.ReadElementContentAsString();
                        if (page < 1 || page > 4 || day < DateTimePicker.MinimumDateTime || amount > 999999999 ||
                            name.Length > 64 || Decimal.Round(amount, 2) != amount)
                            throw new InvalidDataException("Invalid demo entry.");
                        ledger.Add(page, name, day, amount, status);
                    }
                    else throw new InvalidDataException("Unexpected snapshot record.");
                }
                reader.ReadEndElement();
                if (reader.MoveToContent() != XmlNodeType.None || ledger.Data.Skip(1).Any(list => list.Count == 0))
                    throw new InvalidDataException("Incomplete demo snapshot.");
            }
            return ledger;
        }

        private void SaveDemo()
        {
            using (var dialog = new SaveFileDialog { Filter = DemoFilter, DefaultExt = "ismart",
                FileName = "ISmart-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".ismart",
                Title = "Save customers, registers, items, units and colors • Fictional data only" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    using (var buffer = new MemoryStream())
                    {
                        Snapshot(data, units, parts, customers, palette, dark).Save(buffer);
                        buffer.Position = 0;
                        int testColor; bool testDark;
                        ReadSnapshot(buffer, new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase), new List<Part>(), new List<Customer>(), out testColor, out testDark);
                        string path = dialog.FileName;
                        string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                        try
                        {
                            File.WriteAllBytes(temp, buffer.ToArray());
                            if (File.Exists(path)) File.Replace(temp, path, null);
                            else File.Move(temp, path);
                        }
                        finally { if (File.Exists(temp)) File.Delete(temp); }
                    }
                    MessageBox.Show(this, "Saved customers, registers, Item Details, UOM and colors. Drafts are excluded.\nOpen saved demo on the welcome screen to resume.", "ISmart");
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "Could not save snapshot"); }
            }
        }

        private void LoadDemo()
        {
            using (var dialog = new OpenFileDialog { Filter = DemoFilter, Title = "Open a saved ISmart demo" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var values = new SortedDictionary<string,string>(StringComparer.OrdinalIgnoreCase);
                var imported = new List<Part>();
                var clients = new List<Customer>();
                int color; bool night; Ledger restored;
                try
                {
                    using (var stream = File.OpenRead(dialog.FileName))
                        restored = ReadSnapshot(stream, values, imported, clients, out color, out night);
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "Could not open snapshot"); return; }
                units.Clear();
                foreach (var pair in values) units.Add(pair.Key, pair.Value);
                customers = clients; parts = imported; palette = color; dark = night; data = restored;
                AcceptButton = null; tabs.Add(0); Build();
            }
        }

        internal static void CheckSnapshot()
        {
            var ledger = new Ledger();
            ledger.Add(1, "Tools & Parts", ledger.Today, 14.75m, "Paid");
            var source = new Dictionary<string,string> { { "PC", "Piece" } };
            using (var buffer = new MemoryStream())
            {
                var sample = Part.Example("RM-8", "Sheet & plate", "PC");
                sample["Material"] = "Metal"; sample["Shape"] = "Sheet/Plate/Flat";
                sample["Thickness"] = "2"; sample["Width"] = "1000"; sample["Length"] = "2000"; sample["Density"] = "7.85";
                decimal kg;
                if (sample.Calculate() != null || !Part.Number(sample["Weight"],out kg) || kg != 31.4m)
                    throw new Exception("Sheet weight");
                sample["SpecColour"] = "Silver"; sample["Colour"] = "Grey"; sample["Applicable"] = "Yes";
                sample["Sheet"] = "Blank"; sample["LengthPlus"] = "0.25"; sample["Attachment"] = "drawing.pdf";
                var items = new List<Part>();
                var client = Customer.Sample("C001", "A & B", "Chennai");
                client.People.Add(new[] { "Demo","Sales","Manager","test@example.com","","","","","01" });
                var clients = new List<Customer>();
                Snapshot(ledger, source, new List<Part> { sample }, new List<Customer> { client }, 2, true).Save(buffer);
                buffer.Position = 0;
                int color; bool night;
                var restored = new Dictionary<string,string>();
                var check = ReadSnapshot(buffer, restored, items, clients, out color, out night);
                if (clients.Count != 1 || clients[0].Xml() != client.Xml()) throw new Exception("Customer snapshot");
                client.Data["GstType"]="Register";
                string field;
                if(client.Check(out field)==null || field!="Gstin") throw new Exception("Missing GSTIN");
                if (items.Count != 1 || Part.KeysList.Any(k => items[0][k] != sample[k])) throw new Exception("Item snapshot");
                sample["Shape"] = "Solid Round"; sample["Width"] = "20"; sample["Length"] = "1000";
                if (sample.Calculate() != null || !Part.Number(sample["Weight"],out kg) || kg != 2.4649m)
                    throw new Exception("Round weight");
                string bad;
                sample["Hsn"] = "";
                if (sample.Validate(source.Keys, out bad) == null || bad != "Hsn") throw new Exception("Item HSN check");
                sample["Hsn"] = "7208"; sample["Purchase"] = "Missing";
                if (sample.Validate(source.Keys, out bad) == null || bad != "Purchase") throw new Exception("Item UOM check");
                if (color != 2 || !night || restored["PC"] != "Piece" || check.Data[1].Last().Name != "Tools & Parts")
                    throw new Exception("Snapshot test");
                for (int i = 1; i <= 4; i++)
                    if (check.Total(i, 30) != ledger.Total(i, 30)) throw new Exception("Register snapshot");
            }
        }

        private void Login()
        {
            AcceptButton = null;
            ClearControls(this);
            data = null;
            DismissBrowser();
            favorites.Clear(); recentScreens.Clear();
            rangeIndex = new int[5]; statusIndex = new int[5]; sortIndex = new int[5];
            statuses = new ComboBox[5]; periods = new ComboBox[5];
            ResetScreens();
            views.Clear(); filters.Clear(); tables.Clear(); remembered.Clear(); tabs.Clear(); nav.Clear();
            days = 7; active = 0; chartPage = 1;
            BackColor = Paper;
            var box = Put(this, new Panel { BackColor = Surface }, (ClientSize.Width - 790) / 2, (ClientSize.Height - 416) / 2, 790, 416);
            box.Anchor = AnchorStyles.None;
            var left = Put(box, new WelcomeArt(Jade), 0, 0, 344, 416);
            Caption(left, "ISmart   /   ERP", 77, 38, 242, 36, 20, Color.White, true);
            Caption(left, "Manufacturing\nworkspace", 30, 119, 305, 100, 34, Color.White, true);
            Caption(left, "OFFLINE DEMO     /     V8.2", 34, 226, 277, 28, 13, Color.White, true);
            Caption(box, "Welcome back", 386, 46, 350, 50, 30, Ink, true);
            Caption(box, "DEMO PROFILE", 387, 128, 335, 22, 12, Muted, true);
            Caption(box, "Operations manager", 387, 153, 340, 34, 19, Ink, true);
            Caption(box, "Use fictional data only. Save a snapshot from\nTools before you sign out or exit.", 387, 205, 362, 58, 15, Muted);
            AcceptButton = ActionButton(box, "Enter demo    →", 387, 288, 358, 48, delegate
            {
                AcceptButton = null;
                data = new Ledger(); tabs.Add(0); Build();
            }, true);
            ActionButton(box, "Open saved demo", 387, 346, 212, 36, LoadDemo);
            ActionButton(box, "Exit", 610, 346, 135, 36, Close);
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
            rail = Put(this, new Panel { BackColor = Deep }, 0, 0, width, ClientSize.Height);
            rail.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            var menu = ActionButton(rail, collapsed ? "☰" : "☰    ISmart ERP", 10, 18, width - 20, 45,
                delegate { collapsed = !collapsed; Build(); });
            menu.BackColor = Deep; menu.ForeColor = Color.White; menu.FlatAppearance.MouseOverBackColor = Jade;
            menu.AccessibleName = "Toggle sidebar";
            Caption(rail, collapsed ? "DEMO" : "OFFLINE DEMO", 18, 78, width - 22, 24, 12, Highlight, true);
            MakeNavigation(width);
            var signout = ActionButton(rail, collapsed ? "Out" : "Sign out", 10, rail.Height - 64, width - 20, 40, delegate
            {
                if (MessageBox.Show(this, "Sign out? Changes since your last saved snapshot will be lost.", "ISmart", MessageBoxButtons.YesNo) == DialogResult.Yes) Login();
            });
            signout.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            int x = width + 20, w = ClientSize.Width - width - 40;
            var find = new UnitMaster.UnitButton(this, this, "Search screens     Ctrl+K", "search", false, FindScreen);
            find.SetBounds(x, 16, 206, 40);
            openTabs = new UnitMaster.UnitButton(this, this, "Open tabs", "tabs", false, BrowseTabs);
            openTabs.SetBounds(x + 214, 16, 150, 40);
            var tools = new UnitMaster.UnitButton(this, this, "Tools", "menu", false, ShowTools);
            tools.SetBounds(x + 372, 16, 93, 40);
            toolsButton = tools;
            var theme = new UnitMaster.UnitButton(this, this, dark ? "Light mode" : "Dark mode", dark ? "sun" : "moon", false,
                delegate { dark = !dark; Build(); });
            theme.SetBounds(x + w - 128, 16, 128, 40);
            theme.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            var today = Caption(this, data.Today.ToString("ddd, dd MMM yyyy"), x + w - 289, 16, 156, 40, 14, Muted);
            today.Anchor = theme.Anchor;
            today.Visible = w >= 765;
            theme.LocationChanged += delegate { today.Visible = theme.Left >= x + 637; };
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
            for (int i = 0; i < nav.Count; i++) nav[i].BackColor = (i == 0 ? active == 0 : active >= FirstScreen && Modules[i - 1] == ScreenInfo(active)[0]) ? Jade : Deep;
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

        private void PaintActiveTab(object sender, PaintEventArgs e)
        {
            var tab = (Button)sender;
            using (var brush = new SolidBrush(dark ? Accent : Color.White))
                e.Graphics.FillRectangle(brush, 12, tab.Height - 3, tab.Width - 24, 3);
        }

        private void ClosePage(int page)
        {
            if (page == 0 || !tabs.Contains(page)) return;
            RememberFields(page);
            if (filters.ContainsKey(page)) remembered[page] = filters[page].Text;
            int position = tabs.IndexOf(page);
            tabs.RemoveAt(position);
            if (page < FirstScreen) periods[page] = statuses[page] = null;
            int oldest = RememberClosed(closedTabs, page);
            if (oldest >= 0)
            {
                snapshots.Remove(oldest);
                remembered.Remove(oldest);
                if (oldest < FirstScreen) statusIndex[oldest] = rangeIndex[oldest] = sortIndex[oldest] = 0;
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
                        Color color = selected ? app.ChartSelection : app.Accent;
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

        private sealed class MetricTile : Button
        {
            private readonly Desk app;
            private readonly int page;
            private readonly string label, amount;
            private readonly decimal[] series;
            private bool hot;
            private readonly Font small = Face(13, true), large = Face(22, true), compact = Face(17, true);

            internal MetricTile(Desk owner, int id, string title)
            {
                app = owner; page = id; label = title;
                amount = owner.Amount(id, owner.data.Total(id, owner.days));
                series = Enumerable.Range(1, owner.days).Select(n => owner.data.Data[id]
                    .Where(r => r.Day == owner.data.Today.AddDays(n - owner.days)).Sum(r => r.Value)).ToArray();
                Text = title + " " + amount;
                AccessibleName = Text + ". Open " + Ledger.Pages[id];
                Cursor = Cursors.Hand;
                DoubleBuffered = true;
                FlatStyle = FlatStyle.Flat;
                FlatAppearance.BorderSize = 0;
                MouseEnter += delegate { hot = true; Invalidate(); };
                MouseLeave += delegate { hot = false; Invalidate(); };
                Click += delegate { owner.OpenPage(id); };
            }
            protected override void OnPaint(PaintEventArgs e)
            {
                if (Width < 100 || Height < 60) return;
                var g = e.Graphics;
                g.Clear(app.Paper);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                var color = app.Accent;
                using (var path = ScreenBrowser.Round(new Rectangle(1,1,Width-3,Height-3), 13))
                using (var bg = new SolidBrush(hot ? app.Hover : app.Surface))
                using (var edge = new Pen(Focused || hot ? color : Color.FromArgb(42, app.Muted), Focused ? 2 : 1))
                { g.FillPath(bg, path); g.DrawPath(edge, path); }
                var flags = TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter;
                TextRenderer.DrawText(g, label, small, new Rectangle(14,7,Width-30,21), app.Muted, flags);
                TextRenderer.DrawText(g, amount, TextRenderer.MeasureText(amount,large).Width > Width-28 ? compact : large,
                    new Rectangle(13,28,Width-26,34), app.Ink, flags);
                TextRenderer.DrawText(g, Ledger.Pages[page] + "   →", small, new Rectangle(14,66,105,22), color, flags);
                decimal peak = Math.Max(1m,series.Max());
                int span = Math.Min(100, Width - 135);
                var points = new PointF[series.Length];
                for (int i = 0; i < series.Length; i++)
                    points[i] = new PointF(Width-18-span + span*i/(series.Length-1f), 86 - 21*(float)(series[i]/peak));
                using (var pen = new Pen(color, 2f) { LineJoin = LineJoin.Round })
                    g.DrawLines(pen, points);
            }
            protected override void Dispose(bool disposing)
            {
                if (disposing) { small.Dispose(); large.Dispose(); compact.Dispose(); }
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
                Put(panel, new MetricTile(this, page, labels[i]), (i-1) % cols * cell, 48 + (i-1) / cols * 108, cell-12, 98);
            }
            int y = 48 + 4 / cols * 108;
            var chart = Put(panel, new TrendChart(this, chartPage, days), 0, y, width, 248);
            Caption(chart, "Daily totals", 16, 10, width - 454, 33, 17, Ink, true);
            for (int i = 1; i <= 4; i++)
            {
                int selected = i;
                ActionButton(chart, Ledger.Pages[i], width - 434 + (i - 1) * 106, 10, 102, 32,
                    delegate { chartPage = selected; Dashboard(); }, i == chartPage);
            }
            y += 254;
            Caption(panel, "Needs attention   /   All demo records", 0, y, width, 36, 17, Ink, true);
            for (int i = 1; i <= 3; i++)
            {
                int target = i;
                string state = Ledger.States[i][1];
                int count = data.Data[i].Count(row => row.Status == state);
                int tileWidth = (width + 9) / 3;
                var btn = ActionButton(panel, Ledger.Pages[i] + "   ·   " + state + "  (" + count + ")",
                    (i-1)*tileWidth, y + 37, tileWidth-9, 39, delegate
                    {
                        OpenPage(target);
                        filters[target].Clear();
                        periods[target].SelectedIndex = 0;
                        statuses[target].SelectedIndex = 2;
                    });
                btn.Font = Face(width < 850 ? 12 : 14, true);
            }
            panel.ResumeLayout(true);
        }

        private ComboBox[] periods = new ComboBox[5], statuses = new ComboBox[5];
        private int[] rangeIndex = new int[5], statusIndex = new int[5], sortIndex = new int[5];

        private ComboBox FilterBox(Panel parent, string label, int x, int width, string[] choices, int index)
        {
            var box = Put(parent, new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList,
                FlatStyle = FlatStyle.Flat, BackColor = Surface, ForeColor = Ink, AccessibleName = label,
                Font = Face(14) }, x, 60, width, 30);
            box.Items.AddRange(choices);
            box.SelectedIndex = index;
            return box;
        }

        private void MakeTable(Panel parent, int page)
        {
            int width = body.ClientSize.Width;
            Caption(parent, Ledger.Pages[page], 0, 0, 300, 40, 25, Ink, true);
            var add = ActionButton(parent, "+   New entry", width - 151, 0, 150, 39, () => Edit(page, null), true);
            add.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            int field = Math.Min(282, Math.Max(120, width - 505));
            var query = Put(parent, new TextBox { Font = Face(16), BackColor = Surface, ForeColor = Ink,
                AccessibleName = "Filter rows" }, 0, 59, field, 32);
            filters[page] = query;
            var statusBox = statuses[page] = FilterBox(parent, "Status", field+8, 127,
                new[] { "All statuses", Ledger.States[page][0], Ledger.States[page][1] }, statusIndex[page]);
            var periodBox = periods[page] = FilterBox(parent, "Date range", field+143, 120,
                new[] { "All dates", "Today", "Last 7 days", "Last 30 days" }, rangeIndex[page]);
            var reset = ActionButton(parent, "Clear", field+271, 56, 66, 33, delegate
            {
                query.Clear(); statusBox.SelectedIndex = periodBox.SelectedIndex = 0;
            });
            parent.SizeChanged += delegate
            {
                int fit = Math.Max(92, Math.Min(282, parent.ClientSize.Width - 505));
                query.Width = fit; statusBox.Left = fit+8; periodBox.Left = fit+143; reset.Left = fit+271;
            };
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
            table.ColumnHeadersDefaultCellStyle.BackColor = Deep; table.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            table.ColumnHeadersDefaultCellStyle.SelectionBackColor = Deep;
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
            table.AlternatingRowsDefaultCellStyle.BackColor = Paper;
            table.ColumnHeadersDefaultCellStyle.Font = Face(13, true);
            foreach (DataGridViewColumn column in table.Columns) column.SortMode = DataGridViewColumnSortMode.Automatic;
            table.Sorted += delegate
            {
                if (table.SortedColumn != null)
                    sortIndex[page] = (table.SortedColumn.Index + 1) * (table.SortOrder == SortOrder.Descending ? -1 : 1);
            };
            periodBox.SelectedIndexChanged += delegate { rangeIndex[page] = periodBox.SelectedIndex; Reload(page); };
            statusBox.SelectedIndexChanged += delegate { statusIndex[page] = statusBox.SelectedIndex; Reload(page); };
            query.TextChanged += delegate { Reload(page); };
            if (remembered.ContainsKey(page)) query.Text = remembered[page];
            Reload(page);
        }

        private void Reload(int page)
        {
            string term = filters[page].Text.Trim();
            var table = tables[page]; table.Rows.Clear();
            int span = new[] { 0, 1, 7, 30 }[rangeIndex[page]];
            decimal sum = 0;
            foreach (var row in data.Data[page].OrderByDescending(r => r.Day).ThenByDescending(r => r.Id))
            {
                if (span > 0 && row.Day < data.Today.AddDays(1 - span)) continue;
                if (statusIndex[page] > 0 && row.Status != Ledger.States[page][statusIndex[page]-1]) continue;
                string id = Ledger.Prefix[page] + "-" + row.Id.ToString("0000");
                if ((id + " " + row.Name + " " + row.Status + " " + row.Day.ToString("dd MMM yyyy") + " " + row.Value)
                    .IndexOf(term, StringComparison.OrdinalIgnoreCase) < 0) continue;
                var gridRow = new DataGridViewRow { Tag = row, Height = 36 };
                gridRow.CreateCells(table, id, row.Day, row.Name, row.Value, row.Status);
                table.Rows.Add(gridRow);
                sum += row.Value;
            }
            int sort = sortIndex[page];
            if (sort != 0) table.Sort(table.Columns[Math.Abs(sort)-1], sort < 0 ?
                System.ComponentModel.ListSortDirection.Descending : System.ComponentModel.ListSortDirection.Ascending);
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
                if (box.ShowDialog(this) == DialogResult.OK) { filters[page].Clear(); periods[page].SelectedIndex = statuses[page].SelectedIndex = 0; Reload(page); }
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
