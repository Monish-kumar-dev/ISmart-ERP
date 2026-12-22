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
            units.Clear();
            units.Add("KG", "Kilogram"); units.Add("NOS", "Numbers"); units.Add("MTR", "Metre");
            if (sourceRoot != null) return;
            foreach (string start in new[] { Environment.CurrentDirectory, AppDomain.CurrentDomain.BaseDirectory })
            {
                var dir = new DirectoryInfo(start);
                for (int i = 0; i < 7 && dir != null; i++, dir = dir.Parent)
                    foreach (string folder in new[] { dir.FullName, Path.Combine(dir.FullName, "ERP") })
                        if (File.Exists(Path.Combine(folder, "ISmart.csproj"))) { sourceRoot = folder; return; }
            }
        }

        private void MakeNavigation(int width)
        {
            var list = Put(rail, new Panel { AutoScroll = true }, 0, 109, width, rail.Height - 185);
            list.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            for (int i = 0; i <= Modules.Length; i++)
            {
                string name = i == 0 ? "Overview" : Modules[i - 1];
                int item = i;
                var b = ActionButton(list, collapsed ? name.Substring(0, 2) : "   " + name,
                    6, i * 41, width - SystemInformation.VerticalScrollBarWidth - 13, 37,
                    delegate { if (item == 0) OpenPage(0); else Browse(name); });
                b.TextAlign = collapsed ? ContentAlignment.MiddleCenter : ContentAlignment.MiddleLeft;
                b.AccessibleName = name;
                b.ForeColor = Color.White;
                b.FlatAppearance.MouseOverBackColor = Color.FromArgb(35, 75, 97);
                nav.Add(b);
            }
        }

        private void Browse(string module)
        {
            using (var dialog = Dialog(module ?? "All ERP screens", 516))
            {
                dialog.ClientSize = new Size(730, 516);
                Caption(dialog, module ?? "All ERP screens", 20, 10, 470, 40, 21, Ink, true);
                var status = Caption(dialog, "", 500, 10, 210, 40, 14, Muted);
                var query = Put(dialog, new TextBox { Font = Face(17), BackColor = Surface, ForeColor = Ink,
                    AccessibleName = "Search screen names or form names" }, 20, 61, 492, 34);
                var group = Put(dialog, new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList }, 524, 61, 186, 32);
                group.Items.AddRange(new object[] { "All screens", "Masters", "Transactions", "Reports", "Sample registers" });
                group.SelectedIndex = 0;
                var result = Put(dialog, new ListBox { IntegralHeight = false, HorizontalScrollbar = true,
                    Font = Face(16), BackColor = Surface, ForeColor = Ink, BorderStyle = BorderStyle.FixedSingle }, 20, 108, 690, 310);
                var keys = new List<int>();
                string[] sampleModules = { "Dashboard", "Marketing", "Purchase", "Production", "Payroll" };
                Action filter = delegate
                {
                    string[] words = query.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    result.BeginUpdate();
                    result.Items.Clear(); keys.Clear();
                    foreach (int id in Enumerable.Range(FirstScreen, Index.Length)
                        .OrderByDescending(i => ScreenInfo(i)[4] != "0").ThenBy(i => ScreenInfo(i)[0]).ThenBy(i => PageName(i)))
                    {
                        var f = ScreenInfo(id);
                        if (module != null && module != f[0]) continue;
                        if (group.SelectedIndex > 0 && (string)group.SelectedItem != f[1]) continue;
                        string search = String.Join(" ", f);
                        if (!words.All(w => search.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0)) continue;
                        bool ready = f[4] != "0" || (sourceRoot != null && File.Exists(Path.Combine(sourceRoot, f[3])));
                        result.Items.Add((module == null ? f[0] + "   /   " : "") + f[1] + "   /   " + f[2] +
                            (ready ? "" : "   (source needed)"));
                        keys.Add(id);
                    }
                    for (int i = 0; i < FirstScreen; i++)
                    {
                        if (module != null && module != sampleModules[i]) continue;
                        if (group.SelectedIndex != 0 && group.SelectedIndex != 4) continue;
                        string name = "Sample registers   /   " + sampleModules[i] + "   /   " + Ledger.Pages[i];
                        if (!words.All(w => name.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0)) continue;
                        result.Items.Add(name); keys.Add(i);
                    }
                    result.EndUpdate();
                    if (keys.Count > 0) result.SelectedIndex = 0;
                    status.Text = keys.Count + " results";
                };
                query.TextChanged += delegate { filter(); };
                group.SelectedIndexChanged += delegate { filter(); };
                query.KeyDown += delegate(object sender, KeyEventArgs e)
                {
                    if (e.KeyCode != Keys.Up && e.KeyCode != Keys.Down) return;
                    if (keys.Count > 0) result.SelectedIndex = Math.Max(0, Math.Min(keys.Count - 1, result.SelectedIndex + (e.KeyCode == Keys.Up ? -1 : 1)));
                    e.SuppressKeyPress = true;
                };
                Action select = delegate { if (result.SelectedIndex >= 0) dialog.DialogResult = DialogResult.OK; };
                result.DoubleClick += delegate { select(); };
                dialog.AcceptButton = ActionButton(dialog, "Open screen", 552, 454, 158, 42, select, true);
                dialog.CancelButton = ActionButton(dialog, "Cancel", 420, 454, 120, 42, dialog.Close);
                ActionButton(dialog, "Locate ERP source", 20, 454, 178, 42, delegate
                {
                    using (var pick = new OpenFileDialog { Filter = "ISmart project|ISmart.csproj", Title = "Select the original ISmart.csproj" })
                    {
                        if (pick.ShowDialog(dialog) != DialogResult.OK) return;
                        sourceRoot = Path.GetDirectoryName(pick.FileName);
                        filter();
                    }
                });
                Caption(dialog, "Offline preview   /   No database actions", 20, 420, 660, 26, 13, Muted);
                filter();
                dialog.Shown += delegate { query.Focus(); };
                if (dialog.ShowDialog(this) == DialogResult.OK) OpenPage(keys[result.SelectedIndex]);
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

        private void RememberFields()
        {
            foreach (var view in views.Where(v => v.Key >= FirstScreen))
            {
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

        private void MakeScreen(Panel parent, int page)
        {
            string[] info = ScreenInfo(page);
            int fallback = Int32.Parse(info[4]);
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
            ActionButton(parent, "Other screens", width - 155, 0, 155, 35, () => Browse(info[0]));
            string note = fallback == 5 ? "Working UOM demo   /   Entries reset at sign-out" :
                "Layout preview   /   Draft fields only. Database, posting and printing actions are disabled.";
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
                        button.Enabled = fallback == 5;
                        c = button;
                        break;
                    case "DataGridViewEx": case "DataGridView": case "C1FlexGrid":
                        var table = new DataGridView { AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                            RowHeadersVisible = false, ReadOnly = true, BackgroundColor = Surface, BorderStyle = BorderStyle.FixedSingle,
                            EnableHeadersVisualStyles = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect };
                        table.ColumnHeadersDefaultCellStyle.BackColor = Navy;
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
            if (fallback == 5) BindUnits(controls);
            if (snapshots.ContainsKey(page))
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

        private void BindUnits(Dictionary<string,Control> controls)
        {
            string[] names = { "GrdUOM", "TxtUOMCode", "TxtUOMName", "TxtSUOMCode", "BtnShowAll", "BtnSubmit", "BtnCancel" };
            if (!names.All(controls.ContainsKey)) return;
            var grid = controls["GrdUOM"] as DataGridView;
            var code = controls["TxtUOMCode"] as TextBox;
            var name = controls["TxtUOMName"] as TextBox;
            var search = controls["TxtSUOMCode"] as TextBox;
            if (grid == null || code == null || name == null || search == null) return;
            grid.Columns.Clear();
            grid.Columns.Add("code", "UOM Code"); grid.Columns.Add("name", "UOM Name");
            foreach (string command in new[] { "Edit", "Delete" })
                grid.Columns.Add(new DataGridViewButtonColumn { Text = command, HeaderText = command, UseColumnTextForButtonValue = true });
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.Columns[1].FillWeight = 190;
            string editing = null;
            Action refresh = delegate
            {
                grid.Rows.Clear();
                foreach (var pair in units)
                    if ((pair.Key + " " + pair.Value).IndexOf(search.Text.Trim(), StringComparison.OrdinalIgnoreCase) >= 0)
                        grid.Rows.Add(pair.Key, pair.Value);
            };
            Action reset = delegate { editing = null; code.ReadOnly = false; code.Clear(); name.Clear(); code.Focus(); };
            code.ReadOnly = name.ReadOnly = search.ReadOnly = false;
            search.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.F1) { search.Clear(); refresh(); grid.Focus(); e.SuppressKeyPress = true; }
            };
            controls["BtnCancel"].Click += delegate { reset(); };
            controls["BtnShowAll"].Click += delegate { search.Clear(); refresh(); };
            search.TextChanged += delegate { refresh(); };
            controls["BtnSubmit"].Click += delegate
            {
                string id = code.Text.Trim().ToUpperInvariant();
                if (id == "" || String.IsNullOrWhiteSpace(name.Text)) { MessageBox.Show(this, "Enter a code and name."); return; }
                if (editing == null && units.ContainsKey(id)) { MessageBox.Show(this, "That code exists. Choose Edit to change it."); return; }
                units[id] = name.Text.Trim(); search.Clear(); refresh(); reset();
            };
            grid.CellContentClick += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 2) return;
                string id = Convert.ToString(grid.Rows[e.RowIndex].Cells[0].Value);
                if (e.ColumnIndex == 2)
                {
                    editing = id; code.Text = id; code.ReadOnly = true; name.Text = units[id]; name.Focus();
                }
                else if (MessageBox.Show(this, "Remove " + id + " from this demo?", "UOM", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    units.Remove(id); refresh(); reset();
                }
            };
            refresh();
        }
    }
}
