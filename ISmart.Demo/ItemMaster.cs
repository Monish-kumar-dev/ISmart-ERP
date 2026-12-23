using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;

namespace ISmartDemo
{
    internal sealed partial class Desk
    {
        private List<Part> parts = new List<Part>();

        // The catalog entry is Purchase/Master/FrmItemDetails.designer.cs.
        // Each section uses stable keys for draft recovery, snapshots and export.
        private sealed class Part : Dictionary<string,string>
        {
            internal static readonly string[] Sections = { "Item details", "Stock & UOM", "Material", "Commercial & tax", "Specification", "Revision" };
            internal static readonly string[][] Groups = {
                new[] { "Code:Item code *", "Name:Item name *", "Main:Main group *", "Sub:Sub group *",
                    "Category:Category *", "Customer:Customer part no.", "Type:Item type", "Model:Model name",
                    "Serial:Serial no. applicable *", "Lot:Lot no. required", "Bom:BOM applicable", "Active:Active" },
                new[] { "Uom:UOM *", "Purchase:Purchase UOM *", "Conversion:Conversion type", "Norm:Conversion norms",
                    "Min:Minimum stock qty", "Max:Maximum stock qty", "Reorder:Reorder level qty", "Order:Minimum order qty",
                    "Lead:Lead time", "Expiry:Expiry days", "Work:Workcenter", "Bulk:Bulk issue",
                    "Valuation:Stock valuation", "Inspection:Inspection required", "Certificate:Inspection test certificate", "Location:Location" },
                new[] { "Material:Material type", "Shape:Material shape", "Grade:Grade", "Standard:Standard",
                    "Thickness:Thickness (mm)", "Width:Width / diameter (mm)", "Length:Length (mm)", "Density:Density (g/cm³)",
                    "Weight:Weight / qty (kg)", "Finished:Finished weight", "MaterialSpec:Material spec", "Colour:Color" },
                new[] { "Hsn:HSN no. *", "Commodity:Commodity name", "Cost:Cost", "Landing:Landing cost",
                    "Ledger:Account ledger", "Center:Cost center", "Tax:Tax", "Duty:Excise duty", "Sales:Sales type", "Import:Import items" },
                new[] { "Make:Make", "Class:Class", "Classification:Classification", "Voltage:Voltage", "Watts:Watts",
                    "Pieces:Pieces per bag", "Bags:Bags per bin", "Box:Carton / bin size", "Layers:Layers per box", "Cover:P.E. cover size", "Other:Other requirements" },
                new[] { "Drawing:Drawing no.", "DrawingRev:Drawing rev. no.", "DrawingDate:Drawing rev. date (dd/MM/yyyy)",
                    "CustomerRev:Customer rev. no.", "Revision:Revision", "Reason:Reason for revision" }
            };
            internal static readonly string[] Fields = Groups.SelectMany(g => g).ToArray();
            internal static readonly string[] KeysList = Fields.Select(f => f.Split(':')[0]).ToArray();
            internal static readonly string[] Flags = "Serial Lot Bom Active Bulk Valuation Inspection Certificate Tax Duty Import Revision".Split(' ');
            internal static readonly string[] Numbers = "Min Max Reorder Order Lead Expiry Thickness Width Length Density Weight Finished Cost Landing Voltage Watts Pieces Bags Layers".Split(' ');
            internal Part()
            {
                foreach (string k in KeysList) this[k] = "";
                this["Active"] = "Yes";
            }
            internal static Part Example(string code, string name, string uom)
            {
                var p = new Part();
                p["Code"] = code; p["Name"] = name; p["Uom"] = p["Purchase"] = uom;
                p["Main"] = p["Category"] = "Raw Material"; p["Sub"] = "Sheets"; p["Serial"] = "No"; p["Hsn"] = "7208";
                return p;
            }
            internal static bool Number(string s, out decimal value)
            {
                return Decimal.TryParse(s, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out value)
                    && value >= 0 && value <= 999999999m;
            }
            internal string Validate(IEnumerable<string> units, out string key)
            {
                foreach (string k in "Code Name Main Sub Category Serial Uom Purchase Hsn Active".Split(' '))
                    if (String.IsNullOrWhiteSpace(this[k])) { key = k; return "Complete the required field."; }
                foreach (string k in new[] { "Uom", "Purchase" })
                    if (!units.Contains(this[k], StringComparer.OrdinalIgnoreCase)) { key = k; return "Choose an existing unit from UOM Master."; }
                foreach (string k in Flags)
                    if (this[k] != "" && this[k] != "Yes" && this[k] != "No") { key = k; return "Choose Yes or No."; }
                if (String.Equals(this["Category"], "Raw Material", StringComparison.OrdinalIgnoreCase)
                    && this["Material"] == "Metal" && this["Shape"] == "") { key = "Shape"; return "Choose a material shape for raw metal."; }
                if (this["Revision"] == "Yes" && this["Reason"] == "") { key = "Reason"; return "Enter a reason for this revision."; }
                DateTime day;
                if (this["DrawingDate"] != "" && !DateTime.TryParseExact(this["DrawingDate"], "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out day))
                { key = "DrawingDate"; return "Enter a valid date as dd/MM/yyyy."; }
                decimal value;
                foreach (string k in Numbers)
                    if (this[k] != "" && !Number(this[k], out value)) { key = k; return "Enter a number from 0 to 999999999 using a decimal point."; }
                decimal min, max;
                if (Number(this["Min"], out min) && Number(this["Max"], out max) && max < min)
                { key = "Max"; return "Maximum stock must be at least the minimum."; }
                key = "";
                return null;
            }
            internal string Calculate()
            {
                bool round = this["Shape"] == "Solid Round";
                if (!round && this["Shape"] != "Sheet/Plate/Flat") return "Choose Sheet/Plate/Flat or Solid Round for calculation.";
                decimal w, l, d, t = 0;
                if (!Number(this["Width"], out w) || !Number(this["Length"], out l) || !Number(this["Density"], out d)
                    || (!round && !Number(this["Thickness"], out t)) || w <= 0 || l <= 0 || d <= 0 || (!round && t <= 0))
                    return round ? "Enter positive diameter, length and density." : "Enter positive thickness, width, length and density.";
                // Legacy BtnWeight_Click uses 3.14 for a round section.
                try
                {
                    decimal kg = (round ? 3.14m * w * w / 4m : w * t) * l / 1000000m * d;
                    if (kg > 999999999m) return "Check the dimensions and density.";
                    this["Weight"] = Math.Round(kg, round ? 5 : 3).ToString(CultureInfo.InvariantCulture);
                    return null;
                }
                catch (OverflowException) { return "Check the dimensions and density."; }
            }
        }

        private void SeedParts()
        {
            parts.Clear();
            var sheet = Part.Example("RM-001", "Steel sheet", "KG");
            sheet["Material"] = "Metal"; sheet["Shape"] = "Sheet/Plate/Flat";
            sheet["Width"] = "1000"; sheet["Length"] = "2000"; sheet["Thickness"] = "2"; sheet["Density"] = "7.85";
            sheet.Calculate(); parts.Add(sheet);
            var roller = Part.Example("FG-002", "Guide roller", "NOS");
            roller["Category"] = roller["Main"] = "Finished Goods"; roller["Sub"] = "Machined parts";
            roller["Customer"] = "DEMO-20"; roller["Hsn"] = "8483"; parts.Add(roller);
        }

        private bool UnitInUse(string key)
        {
            return parts.Any(p => String.Equals(p["Uom"], key, StringComparison.OrdinalIgnoreCase) ||
                String.Equals(p["Purchase"], key, StringComparison.OrdinalIgnoreCase));
        }

        private static void WriteParts(XmlElement root, List<Part> rows)
        {
            foreach (var p in rows)
            {
                var node = root.OwnerDocument.CreateElement("item");
                foreach (string k in Part.KeysList) if (p[k] != "") node.SetAttribute(k, p[k]);
                root.AppendChild(node);
            }
        }

        private static void ReadPart(XmlReader reader, List<Part> rows, IEnumerable<string> units)
        {
            var p = new Part();
            foreach (string k in Part.KeysList)
            {
                string v = reader[k];
                if (v == null) continue;
                if (v.Length > 200) throw new InvalidDataException("Item field too long.");
                p[k] = v.Trim();
            }
            string bad;
            string error = p.Validate(units, out bad);
            if (error != null || rows.Any(r => String.Equals(r["Code"], p["Code"], StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException(error ?? "Duplicate item code.");
            rows.Add(p);
            reader.Skip();
        }

        private sealed class ItemPage : Panel
        {
            private readonly Desk app;
            private readonly int page;
            private readonly Panel header, list, form, fields;
            private readonly Button add, export, original, save, cancel, calculate;
            private readonly Button[] tabs = new Button[Part.Groups.Length];
            private readonly TextBox query;
            private readonly ComboBox status;
            private readonly DataGridView grid;
            private readonly Label total, note;
            private readonly Dictionary<string, Control> inputs = new Dictionary<string, Control>();
            private readonly Dictionary<string, Label> labels = new Dictionary<string, Label>();
            private readonly Dictionary<string, int> sections = new Dictionary<string, int>();
            private readonly List<Part> shown = new List<Part>();
            private Part current;
            private bool editing;
            private int section;
            private string order = "Code";
            private bool descending;
            private static readonly string[] Columns = { "Code", "Name", "Category", "Uom", "Customer", "Hsn", "Active" };

            internal ItemPage(Desk owner, int id, Dictionary<string,string> draft)
            {
                app = owner; page = id; DoubleBuffered = true; BackColor = app.Paper;
                Size = owner.body.ClientSize; MinimumSize = new Size(590, 405);
                header = Put(this, new Panel { BackColor = app.Paper }, 0,0,Width,66);
                header.Paint += PaintHeader;
                list = Put(this, new Panel { BackColor = app.Surface }, 0,76,Width,Height-76);
                form = Put(this, new Panel { BackColor = app.Surface, Visible = false }, 0,76,Width,Height-76);
                add = new UnitMaster.UnitButton(app, list, "New item", "save", true, delegate { Edit(null, null); });
                original = new UnitMaster.UnitButton(app, list, "Layout", "menu", false, Original);
                original.AccessibleName = "View original Item Details layout";
                export = new UnitMaster.UnitButton(app, list, "CSV", "export", false, Export);
                var searchLabel = Caption(list, "Search", 15, 15, 59, 28, 13, app.Muted, true);
                searchLabel.Click += delegate { query.Focus(); };
                query = Put(list, new TextBox { BackColor = app.Paper, ForeColor = app.Ink, Font = Face(15),
                    AccessibleName = "Search items, groups, part numbers or HSN" }, 74, 17, 200, 30);
                status = Put(list, new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, FlatStyle = FlatStyle.Flat,
                    BackColor = app.Paper, ForeColor = app.Ink, AccessibleName = "Item status" }, 0,17,114,30);
                status.Items.AddRange(new[] { "All items", "Active", "Inactive" }); status.SelectedIndex = 0;
                grid = new ItemGrid { BackgroundColor = app.Surface, BorderStyle = BorderStyle.None, GridColor = app.Paper,
                    ReadOnly = true, MultiSelect = false, RowHeadersVisible = false, AllowUserToAddRows = false,
                    AllowUserToDeleteRows = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                    AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, EnableHeadersVisualStyles = false,
                    ColumnHeadersHeight = 38, CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal };
                list.Controls.Add(grid);
                grid.ColumnHeadersDefaultCellStyle.BackColor = grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = app.Deep;
                grid.ColumnHeadersDefaultCellStyle.ForeColor = grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.White;
                grid.ColumnHeadersDefaultCellStyle.Font = Face(13,true);
                grid.DefaultCellStyle.BackColor = app.Surface; grid.DefaultCellStyle.ForeColor = app.Ink;
                grid.DefaultCellStyle.SelectionBackColor = app.Hover; grid.DefaultCellStyle.SelectionForeColor = app.Accent;
                grid.AlternatingRowsDefaultCellStyle.BackColor = app.Paper;
                grid.RowTemplate.Height = 40;
                string[] titles = { "Item code", "Item name", "Category", "UOM", "Customer part", "HSN", "Status" };
                int[] weights = { 110, 190, 133, 72, 126, 84, 88 };
                for (int i=0; i<Columns.Length; i++)
                {
                    var col = grid.Columns[grid.Columns.Add(Columns[i], titles[i])];
                    col.FillWeight = weights[i]; col.MinimumWidth = weights[i]*3/4;
                    col.SortMode = DataGridViewColumnSortMode.Programmatic;
                }
                grid.Columns.Add(new DataGridViewButtonColumn { Name = "EditRow", HeaderText = "", Text = "Edit",
                    UseColumnTextForButtonValue = true, FlatStyle = FlatStyle.Flat, FillWeight = 62, MinimumWidth = 54 });
                grid.ColumnHeaderMouseClick += delegate(object sender, DataGridViewCellMouseEventArgs e)
                {
                    if (e.ColumnIndex < 0 || e.ColumnIndex >= Columns.Length) return;
                    string k = Columns[e.ColumnIndex]; descending = order == k && !descending; order = k; Reload();
                };
                grid.CellContentClick += delegate(object sender, DataGridViewCellEventArgs e)
                { if (e.RowIndex >= 0 && e.ColumnIndex == Columns.Length) Edit(shown[e.RowIndex], null); };
                grid.CellDoubleClick += delegate(object sender, DataGridViewCellEventArgs e)
                { if (e.RowIndex >= 0 && e.ColumnIndex < Columns.Length) Edit(shown[e.RowIndex], null); };
                grid.KeyDown += delegate(object sender, KeyEventArgs e)
                {
                    if (e.KeyCode == Keys.Enter && grid.CurrentRow != null)
                    { e.SuppressKeyPress = true; Edit(shown[grid.CurrentRow.Index], null); }
                };
                total = Caption(list, "", 16,0,450,30,13,app.Muted);
                fields = Put(form, new Panel { BackColor = app.Surface, AutoScroll = true }, 0,51,400,200);
                for (int i=0; i<tabs.Length; i++)
                {
                    int index = i;
                    tabs[i] = app.ActionButton(form, Part.Sections[i], 0,0,90,35, delegate { SelectSection(index); });
                    tabs[i].Font = Face(12,true);
                    foreach (string spec in Part.Groups[i]) AddField(spec, i);
                }
                save = new UnitMaster.UnitButton(app, form, "Save", "save", true, Save);
                cancel = new UnitMaster.UnitButton(app, form, "Cancel", "cancel", false, Cancel);
                calculate = new UnitMaster.UnitButton(app, form, "Calculate kg", "filter", false, Calculate);
                note = Caption(form, "", 12,0,250,40,13,app.Muted);
                if (draft != null)
                {
                    query.Text = draft["filter"]; status.SelectedIndex = int.Parse(draft["status"]);
                    order = draft["order"]; descending = draft["desc"] == "True";
                    if (draft.ContainsKey("edit"))
                    {
                        Edit(app.parts.FirstOrDefault(p => p["Code"] == draft["edit"]), draft);
                        SelectSection(int.Parse(draft["section"]));
                    }
                }
                query.TextChanged += delegate { Reload(); };
                status.SelectedIndexChanged += delegate { Reload(); };
                Resize += delegate { Arrange(); };
                Dock = DockStyle.Fill;
                Arrange(); Reload();
            }

            private sealed class ItemGrid : DataGridView { internal ItemGrid() { DoubleBuffered = true; } }

            private void PaintHeader(object sender, PaintEventArgs e)
            {
                if (header.Width < 100) return;
                var rect = new Rectangle(0,0,header.Width-1,header.Height-1);
                var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var path = ScreenBrowser.Round(rect, 13))
                using (var brush = new LinearGradientBrush(rect, app.Deep, app.Jade, 8f))
                using (var small = Face(11,true))
                using (var title = Face(22,true))
                using (var pen = new Pen(Color.FromArgb(46,app.Highlight),1.2f))
                {
                    g.FillPath(brush,path);
                    g.SetClip(path);
                    for (int i=0; i<12; i++) g.DrawEllipse(pen, rect.Width-340+i*10,-56,180,145);
                    TextRenderer.DrawText(g,"PURCHASE    /    MASTERS",small,new Point(17,9),app.Highlight);
                    TextRenderer.DrawText(g, editing ? (current == null ? "New item" : "Edit item") : "Item Details",title,new Point(15,25),Color.White);
                    TextRenderer.DrawText(g, editing ? "Offline draft" : "Item Master   /   " + app.parts.Count + " items",small,
                        new Rectangle(rect.Width-210,0,190,rect.Height),Color.White,TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
                }
            }

            private void Arrange()
            {
                int w = ClientSize.Width, h = ClientSize.Height - 76;
                if (w < 590) return;
                header.Width = w; header.Invalidate();
                list.Size = form.Size = new Size(w,h);
                add.SetBounds(w-130,10,116,37); export.SetBounds(w-218,10,82,37); original.SetBounds(w-321,10,97,37);
                status.Left = w-445; query.Width = status.Left-84;
                grid.SetBounds(12,57,w-24,h-98); total.SetBounds(16,h-38,w-32,33);
                int row = w < 765 ? 3 : 6;
                for(int i=0; i<tabs.Length; i++) tabs[i].SetBounds(8 + (i%row)*((w-16)/row), 7+34*(i/row), (w-16)/row-2,32);
                int top = row == 3 ? 79 : 45;
                fields.SetBounds(0,top,w,h-top-58);
                save.SetBounds(w-117,h-48,103,38); cancel.SetBounds(w-226,h-48,103,38);
                calculate.SetBounds(w-370,h-48,138,38);
                note.SetBounds(14,h-52,w-(section==2 ? 390 : 246),45);
                int cols = w < 825 ? 2 : w < 1140 ? 3 : 4;
                int cell = (w-36-SystemInformation.VerticalScrollBarWidth)/cols;
                fields.SuspendLayout();
                fields.AutoScrollPosition = Point.Empty;
                int n = 0;
                foreach (string k in Part.KeysList)
                {
                    bool show = sections[k] == section;
                    labels[k].Visible = inputs[k].Visible = show;
                    if (!show) continue;
                    int x = 17 + (n%cols)*cell, y = 5 + (n/cols)*65;
                    labels[k].SetBounds(x,y,cell-13,22);
                    inputs[k].SetBounds(x,y+24,cell-13,28);
                    n++;
                }
                fields.ResumeLayout(true);
            }
            private void AddField(string spec, int index)
            {
                string[] pair = spec.Split(':'); string k = pair[0];
                labels[k] = Caption(fields, pair[1], 0,0,120,22,13,app.Muted,true);
                sections[k] = index;
                string[] choices = null;
                if (Part.Flags.Contains(k)) choices = new[] { "Yes", "No" };
                switch (k)
                {
                    case "Uom": case "Purchase": choices = app.units.Keys.ToArray(); break;
                    case "Category": choices = new[] { "Raw Material", "Finished Goods", "Semi Finished", "Consumables" }; break;
                    case "Material": choices = new[] { "Metal", "Plastic" }; break;
                    case "Shape": choices = new[] { "Sheet/Plate/Flat", "Solid Round", "Round Tube", "Rectangular Tube",
                        "Square Bar", "Square Tube", "Angles", "Hexagonal Bar", "Perforated Sheet" }; break;
                    case "Conversion": choices = new[] { "Direct", "Converted" }; break;
                    case "Sales": choices = new[] { "NPD", "Regular", "Discrete" }; break;
                    case "Classification": choices = new[] { "A","B","C","D" }; break;
                }
                Control input;
                if (choices != null)
                {
                    var box = new ComboBox { FlatStyle = FlatStyle.Flat, DropDownStyle = Part.Flags.Contains(k) ?
                        ComboBoxStyle.DropDownList : ComboBoxStyle.DropDown, MaxLength = 200 };
                    box.Items.Add(""); box.Items.AddRange(choices);
                    if (k == "Uom" || k == "Purchase") box.DropDown += delegate
                    {
                        string old = box.Text;
                        box.Items.Clear(); box.Items.AddRange(app.units.Keys.ToArray()); box.Text = old;
                    };
                    input = box;
                }
                else input = new TextBox { MaxLength = 200, BorderStyle = BorderStyle.FixedSingle };
                input.AccessibleName = pair[1]; input.Font = Face(15);
                input.BackColor = app.Paper; input.ForeColor = app.Ink;
                inputs[k] = input; fields.Controls.Add(input);
            }

            private void SelectSection(int i)
            {
                section = i;
                for (int j=0; j<tabs.Length; j++)
                {
                    tabs[j].BackColor = j == i ? app.Jade : app.Paper;
                    tabs[j].ForeColor = j == i ? Color.White : app.Ink;
                    tabs[j].FlatAppearance.MouseOverBackColor = j == i ? app.RailHover : app.Hover;
                }
                calculate.Visible = i == 2;
                note.ForeColor = app.Muted; note.Text = i == 2 ? "Sheet or solid round" : "* Required    ·    Ctrl+S to save";
                Arrange();
            }

            internal Dictionary<string,string> Draft()
            {
                var d = new Dictionary<string,string> { { "filter", query.Text }, { "status", status.SelectedIndex.ToString() },
                    { "order", order }, { "desc", descending.ToString() } };
                if (editing)
                {
                    d["edit"] = current == null ? "" : current["Code"]; d["section"] = section.ToString();
                    foreach (var pair in inputs) d[pair.Key] = pair.Value.Text;
                }
                return d;
            }

            private void Edit(Part row, Dictionary<string,string> draft)
            {
                current = row; editing = true;
                Dictionary<string,string> data = draft ?? row ?? new Part();
                foreach (string k in Part.KeysList) inputs[k].Text = data[k];
                ((TextBox)inputs["Code"]).ReadOnly = row != null;
                save.Text = row == null ? "Save" : "Update";
                list.Visible = false; form.Visible = true;
                SelectSection(0); header.Invalidate();
                inputs[row == null ? "Code" : "Name"].Focus();
            }

            private Part Read()
            {
                var p = new Part();
                foreach (var pair in inputs) p[pair.Key] = pair.Value.Text.Trim();
                return p;
            }

            private void Cancel()
            {
                var old = current ?? new Part();
                if (inputs.Any(pair => pair.Value.Text != old[pair.Key]) &&
                    MessageBox.Show(app, "Discard changes to this item?", "Item Details", MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                ShowList();
            }

            private void ShowList()
            {
                editing = false; current = null; form.Visible = false; list.Visible = true;
                header.Invalidate(); Reload(); query.Focus();
            }

            private void Fail(string k, string error)
            {
                SelectSection(sections[k]);
                note.Text = error; note.ForeColor = app.dark ? Color.LightSalmon : Color.Firebrick;
                fields.ScrollControlIntoView(inputs[k]); inputs[k].Focus();
            }

            private void Calculate()
            {
                var p = Read();
                string error = p.Calculate();
                if (error != null) { MessageBox.Show(app,error,"Calculate weight"); return; }
                inputs["Weight"].Text = p["Weight"]; fields.ScrollControlIntoView(inputs["Weight"]);
                note.Text = p["Weight"] + " kg / qty"; note.ForeColor = app.Accent;
            }

            private void Save()
            {
                var p = Read();
                if (current == null) p["Code"] = p["Code"].ToUpperInvariant();
                else p["Code"] = current["Code"];
                foreach (string k in new[] { "Uom", "Purchase" })
                    p[k] = app.units.Keys.FirstOrDefault(x => String.Equals(x,p[k],StringComparison.OrdinalIgnoreCase)) ?? p[k];
                string key;
                string error = p.Validate(app.units.Keys, out key);
                if (error != null) { Fail(key,error); return; }
                if (app.parts.Any(r => r != current && String.Equals(p["Code"],r["Code"],StringComparison.OrdinalIgnoreCase)))
                { Fail("Code","This item code already exists."); return; }
                if (app.parts.Any(r => r != current && String.Equals(p["Name"],r["Name"],StringComparison.OrdinalIgnoreCase)) &&
                    MessageBox.Show(app,"Another item has this name. Keep it?", "Item Details", MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                if (current == null) app.parts.Add(p); else app.parts[app.parts.IndexOf(current)] = p;
                query.Clear(); status.SelectedIndex = 0; ShowList();
                grid.CurrentCell = grid.Rows[shown.IndexOf(p)].Cells[0];
                total.Text = p["Code"] + " saved in this demo. Use Tools to save a snapshot.";
            }

            private void Reload()
            {
                string[] terms = query.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                var matches = app.parts.Where(p => (status.SelectedIndex == 0 || p["Active"] == (status.SelectedIndex == 1 ? "Yes" : "No"))
                    && terms.All(word => p.Values.Any(x => x.IndexOf(word,StringComparison.OrdinalIgnoreCase) >= 0)));
                shown.Clear();
                shown.AddRange(descending ? matches.OrderByDescending(p => p[order],StringComparer.OrdinalIgnoreCase)
                    : matches.OrderBy(p => p[order],StringComparer.OrdinalIgnoreCase));
                grid.Rows.Clear();
                foreach (var p in shown) grid.Rows.Add(p["Code"],p["Name"],p["Category"],p["Uom"],p["Customer"],p["Hsn"],
                    p["Active"] == "Yes" ? "Active" : "Inactive");
                foreach (string k in Columns) grid.Columns[k].HeaderCell.SortGlyphDirection = k == order ?
                    (descending ? SortOrder.Descending : SortOrder.Ascending) : SortOrder.None;
                total.Text = shown.Count + " of " + app.parts.Count + " items    ·    Ctrl+F search    ·    Double-click to edit    ·    Ctrl+N new";
                export.Enabled = shown.Count > 0;
            }

            private void Original()
            {
                using (var box = new Form { Text = "Original Item Details   /   Layout preview", StartPosition = FormStartPosition.CenterParent,
                    Size = new Size(app.Width - 60, app.Height - 60), BackColor = app.Paper })
                {
                    var panel = new Panel { AutoScroll = true, Dock = DockStyle.Fill };
                    box.Controls.Add(panel);
                    app.MakeScreen(panel, page, true);
                    box.ShowDialog(app);
                }
            }

            private static string Quote(string s)
            {
                if (s.Length > 0 && "=+-@".IndexOf(s[0]) >= 0) s = "'" + s;
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }

            private void Export()
            {
                using (var file = new SaveFileDialog { Filter = "CSV (*.csv)|*.csv", FileName = "ItemDetails.csv" })
                {
                    if (file.ShowDialog(app) != DialogResult.OK) return;
                    try
                    {
                        using (var writer = new StreamWriter(file.FileName, false, new UTF8Encoding(true)))
                        {
                            writer.WriteLine(String.Join(",", Part.Fields.Select(f => Quote(f.Split(':')[1].TrimEnd(' ', '*')))));
                            foreach (var row in shown) writer.WriteLine(String.Join(",", Part.KeysList.Select(k => Quote(row[k]))));
                        }
                    }
                    catch (IOException ex) { MessageBox.Show(app,ex.Message,"Export"); }
                    catch (UnauthorizedAccessException ex) { MessageBox.Show(app,ex.Message,"Export"); }
                }
            }

            protected override bool ProcessCmdKey(ref Message msg, Keys key)
            {
                if (editing && key == (Keys.Control | Keys.S)) { Save(); return true; }
                if (editing && key == Keys.Escape) { Cancel(); return true; }
                if (!editing && key == (Keys.Control | Keys.N)) { Edit(null,null); return true; }
                if (!editing && key == (Keys.Control | Keys.F)) { query.Focus(); query.SelectAll(); return true; }
                return base.ProcessCmdKey(ref msg,key);
            }
        }
    }
}
