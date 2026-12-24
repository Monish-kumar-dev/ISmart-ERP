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
            internal static readonly string[] Sections = { "Item Details", "Commercial & Tax", "Specification" };
            internal static readonly string[][] Groups = {
                new[] { "Code:Item code *", "Name:Item name *", "Main:Main group *", "Sub:Sub group *",
                    "Category:Category *", "Customer:Customer part no.", "Type:Item type", "Model:Mould name",
                    "Serial:Serial no. applicable *", "Lot:Lot no. required", "Bom:BOM applicable", "Active:Active" },
                new[] { "Uom:UOM *", "Purchase:Purchase UOM *", "Conversion:Conversion type", "Norm:Conversion norms",
                    "Min:Minimum stock qty", "Max:Maximum stock qty", "Reorder:Reorder level qty", "Order:Minimum order qty",
                    "Lead:Lead time", "Expiry:Expiry days", "Work:Workcenter", "Bulk:Bulk issue",
                    "Valuation:Stock valuation", "Inspection:Inspection required", "Certificate:Inspection test certificate", "Location:Location" },
                new[] { "Material:Material type", "Shape:Material shape", "Grade:Grade", "Standard:Standard",
                    "Thickness:Thickness (mm)", "Width:Width / diameter (mm)", "Length:Length (mm)", "Density:Density (g/cm³)",
                    "Weight:Weight / qty (kg)", "Finished:Finished weight", "MaterialSpec:Material spec", "Colour:Material color" },
                new[] { "Hsn:HSN no. *", "Commodity:Commodity name", "Cost:Cost", "Landing:Landing cost",
                    "Ledger:Account ledger", "Center:Cost center", "Tax:Tax", "Duty:Excise duty", "Sales:Sales type", "Import:Import items" },
                new[] { "Make:Make", "Class:Class", "Classification:Classification", "Voltage:Voltage", "Watts:Watts",
                    "Pieces:Pieces per bag", "Bags:Bags per bin", "Box:Carton / bin size", "Layers:Layers per box", "Cover:P.E. cover size", "Other:Other requirements" },
                new[] { "Drawing:Drawing no.", "DrawingRev:Drawing rev. no.", "DrawingDate:Drawing rev. date (dd/MM/yyyy)",
                    "CustomerRev:Customer rev. no.", "Revision:Revision", "Reason:Reason for revision" },
                new[] { "Chemical:Chemical Name", "ColorCode:Color code", "Attachment:Attachment name", "Tolerance:Tolerance applicable",
                    "LengthPlus:Length plus", "LengthMinus:Length minus", "WidthPlus:Width plus", "WidthMinus:Width minus",
                    "ThicknessPlus:Thickness plus", "ThicknessMinus:Thickness minus", "WeightPlus:Weight plus", "WeightMinus:Weight minus",
                    "PerMetre:Weight per metre", "Area:Square metre", "Sheet:Sheet convert into", "LedgerName:Ledger name",
                    "Applicable:TEKNOVATE-PILLAIPAKKAM applicable", "SpecColour:Specification colour" }
            };
            internal static readonly string[] Fields = Groups.SelectMany(g => g).ToArray();
            internal static readonly string[] KeysList = Fields.Select(f => f.Split(':')[0]).ToArray();
            internal static readonly string[] Flags = "Serial Lot Bom Active Bulk Valuation Inspection Certificate Tax Duty Import Revision Tolerance Applicable".Split(' ');
            internal static readonly string[] Numbers = "Min Max Reorder Order Lead Expiry Thickness Width Length Density Weight Finished Cost Landing Voltage Watts Pieces Bags Layers LengthPlus LengthMinus WidthPlus WidthMinus ThicknessPlus ThicknessMinus WeightPlus WeightMinus Area PerMetre".Split(' ');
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
            private readonly Button add, export, original, save, cancel;
            private readonly Button[] tabs = new Button[Part.Sections.Length];
            private readonly TextBox query;
            private readonly ComboBox status;
            private readonly DataGridView grid;
            private readonly Label total, note;
            private readonly Dictionary<string, Control> inputs = new Dictionary<string, Control>();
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
                    tabs[i].UseMnemonic = false;
                }
                save = new UnitMaster.UnitButton(app, form, "Save", "save", true, Save);
                cancel = new UnitMaster.UnitButton(app, form, "Cancel", "cancel", false, Cancel);
                BuildSheets();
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
                list.Size = new Size(w,h);
                add.SetBounds(w-130,10,116,37); export.SetBounds(w-218,10,82,37); original.SetBounds(w-321,10,97,37);
                status.Left = w-445; query.Width = status.Left-84;
                grid.SetBounds(12,57,w-24,h-98); total.SetBounds(16,h-38,w-32,33);
                int width = Math.Min(202,(w-16)/3);
                form.SetBounds(0,0,w,ClientSize.Height);
                for (int i=0;i<tabs.Length;i++) tabs[i].SetBounds(7+i*width,5,width-2,31);
                fields.SetBounds(4,39,w-8,ClientSize.Height-86);
                save.SetBounds(w/2-110,ClientSize.Height-43,106,37);
                cancel.SetBounds(w/2+4,ClientSize.Height-43,106,37);
                note.SetBounds(10,ClientSize.Height-46,w/2-125,44);
                if (editing) ArrangeSheet();
            }

            // Coordinates follow the three original FrmItemDetails pages. Only the sheet
            // scrolls, leaving the page selector and submit/cancel controls in reach.
            private readonly Panel[] sheets = new Panel[Part.Sections.Length];
            private readonly Dictionary<Control,Rectangle> positions = new Dictionary<Control,Rectangle>();
            private Part initial;
            private int building;
            private RadioButton cut, blank;
            private CheckBox allLocations;
            private void ArrangeSheet()
            {
                fields.SuspendLayout();
                fields.AutoScrollPosition = Point.Empty;
                for (int i=0;i<sheets.Length;i++) sheets[i].Visible = i == section;
                var sheet = sheets[section];
                int w = fields.Width, h = fields.Height;
                if (h < 454) w -= SystemInformation.VerticalScrollBarWidth;
                if (w < 1080) h -= SystemInformation.HorizontalScrollBarHeight;
                w = Math.Max(1080,w);
                h = Math.Max(454,Math.Min(606,h));
                sheet.SuspendLayout();
                sheet.SetBounds(0,0,w,h);
                foreach (Control child in sheet.Controls)
                {
                    Rectangle r = positions[child];
                    child.SetBounds(r.X*w/1240,r.Y*h/510,r.Width*w/1240,Math.Max(21,r.Height*h/510));
                }
                sheet.ResumeLayout(true);
                fields.ResumeLayout(true);
            }

            private T Place<T>(T c, int x, int y, int width, int height = 24) where T : Control
            {
                positions.Add(c,new Rectangle(x,y,width,height));
                sheets[building].Controls.Add(c);
                return c;
            }

            private Label LabelAt(string text,int x,int y,int width, bool heading = false)
            {
                return Place(new Label { Text = text, UseMnemonic = false, BackColor = Color.Transparent,
                    ForeColor = heading ? app.Accent : app.Ink, Font = Face(12,heading),
                    TextAlign = heading ? ContentAlignment.MiddleLeft : ContentAlignment.MiddleRight },x,y,width);
            }

            private void Field(string k, string label, int left, int x, int y, int width)
            {
                if (label != "") LabelAt(label, left,y,x-left-7);
                AddField(Part.Fields.First(f => f.StartsWith(k + ":",StringComparison.Ordinal)),building);
                Place(inputs[k],x,y,width);
            }

            private void Tick(string k,string text,int x,int y,int width)
            {
                sections[k] = building;
                inputs[k] = Place(new CheckBox { Text = text, AccessibleName = text == "" ? "Location applicable" : text,
                    Font = Face(12), ForeColor = app.Ink, BackColor = Color.Transparent,
                    CheckAlign = text == "" ? ContentAlignment.MiddleCenter : ContentAlignment.MiddleLeft }, x,y,width);
            }

            private Button SmallButton(string text,int x,int y,int w,Action click)
            {
                var b = app.ActionButton(sheets[building],text,0,0,w,25,click,true);
                b.Font = Face(12,true);
                positions[b] = new Rectangle(x,y,w,25);
                return b;
            }

            private void Dimension(string k,string title,int x)
            {
                LabelAt(title,x,169,75);
                Field(k,"",0,x+4,195,73);
                Field(k+"Plus","+",x+78,x+101,181,65);
                Field(k+"Minus","−",x+78,x+101,211,65);
            }

            private void BuildSheets()
            {
                for(int i=0;i<sheets.Length;i++)
                {
                    var pagePanel = sheets[i] = new Panel { BackColor = app.Surface, Visible = false };
                    fields.Controls.Add(pagePanel);
                    int id = i;
                    pagePanel.Paint += delegate(object sender, PaintEventArgs e)
                    {
                        if (pagePanel.Width < 1 || pagePanel.Height < 1) return;
                        e.Graphics.ScaleTransform(pagePanel.Width/1240f,pagePanel.Height/510f);
                        using (var edge = new Pen(Blend(app.Surface,app.Accent,30)))
                        {
                            if (id == 0)
                            {
                                e.Graphics.DrawRectangle(edge,4,3,659,502);
                                e.Graphics.DrawRectangle(edge,669,3,565,502);
                                e.Graphics.DrawRectangle(edge,680,164,544,79);
                                e.Graphics.DrawRectangle(edge,680,313,254,63);
                            }
                            if (id == 1) e.Graphics.DrawRectangle(edge,116,137,500,183);
                            if (id == 2) e.Graphics.DrawRectangle(edge,809,12,397,273);
                        }
                    };
                    pagePanel.Resize += delegate { pagePanel.Invalidate(); };
                }
                building = 0;
                Field("Main","Main Group *",8,148,9,150);
                SmallButton("F1",303,8,42,delegate { Lookup("Main"); });
                Field("Sub","Sub Group *",350,463,9,174);
                Field("Code","Item Code *",8,148,35,150);
                Field("Customer","Customer Part No.",302,463,35,174);
                Field("Name","Item Name *",8,148,61,222);
                Field("Purchase","Purchase UOM *",371,509,61,128);
                Field("Uom","UOM *",8,148,87,115);
                Field("Norm","Conversion Norms",327,509,87,128);
                Field("Cost","Cost",8,148,113,115);
                Field("Valuation","Stock Valuation",328,509,113,128);
                Field("Category","Category *",8,148,139,150);
                Field("Inspection","Inspection Required",316,509,139,128);
                Field("Import","Import Items",8,148,165,150);
                Field("Max","Maximum Stock Qty",316,509,165,128);
                Field("Min","Minimum Stock Qty",7,148,191,150);
                Field("Order","Minimum Order Qty",316,509,191,128);
                Field("Reorder","Reorder Level Qty",7,148,217,150);
                Field("Serial","Serial No. Applicable *",316,509,217,128);
                Field("Conversion","Conversion Type",8,148,243,150);
                Field("Bom","BOM Applicable",316,509,243,128);
                Field("Model","Mould Name",8,148,269,150);
                Field("Type","Item Type",316,509,269,128);
                Field("Drawing","Drawing No.",8,148,295,150);
                Field("Sales","Sales Type",316,509,295,128);
                Field("DrawingRev","Drawing Rev No.",8,148,321,71);
                Field("DrawingDate","",0,221,321,153);
                Field("Lot","Lot No. Required",376,509,321,128);
                Field("Attachment","Attach File",8,148,347,130);
                SmallButton("Browse",283,346,91,BrowseFile);
                Field("CustomerRev","Customer Rev No.",376,509,347,128);
                Field("Work","Workcenter",8,148,373,150);
                Tick("Bulk","Bulk Issue",406,373,114);
                Tick("Active","Inactivate",526,373,123);
                LabelAt("Filename only • offline",148,397,239,true);
                Field("Certificate","Inspection Test Certificate",8,211,423,126);
                Field("Lead","Lead Time",364,509,423,128);
                Field("Expiry","Expiry Days",8,211,449,126);
                Tick("Revision","Revision",16,476,111);
                Field("Reason","Reason",138,211,476,426);

                Field("Material","Material Type",673,790,9,163);
                Field("Chemical","Chemical Name",954,1089,9,132);
                Field("Shape","Material Shape",673,790,36,163);
                Field("Standard","Standard",673,790,63,163);
                Field("Grade","Grade",673,790,90,163);
                Field("ColorCode","Color",673,790,117,68);
                Field("Colour","",0,860,117,174);
                LabelAt("Dimensions  (mm)",688,140,231,true);
                Dimension("Length","Length",687);
                Dimension("Width","Width / Ø",868);
                Dimension("Thickness","Thickness",1049);
                LabelAt("×",853,194,16,true); LabelAt("×",1034,194,16,true);
                Tick("Tolerance","Tolerance Applicable",680,250,183);
                Field("Density","Density",864,938,250,92);
                Field("WeightPlus","+",1110,1149,250,69);
                SmallButton("Calculate Weight",875,278,155,Calculate);
                Field("Weight","Wght / Qty",1032,1118,279,100);
                Field("WeightMinus","−",1110,1149,308,69);
                LabelAt("Sheet Convert Into",693,317,223,true);
                var options = Place(new Panel { BackColor = app.Surface },689,342,237,30);
                inputs["Sheet"] = options; sections["Sheet"] = 0;
                cut = Put(options,new RadioButton { Text = "Cut Bit", Font = Face(12), ForeColor = app.Ink },4,0,90,23);
                blank = Put(options,new RadioButton { Text = "Blank", Font = Face(12), ForeColor = app.Ink },100,0,85,23);
                Field("PerMetre","Wght / Mtr",949,1118,337,100);
                Field("Landing","Landing Cost",949,1118,365,100);
                Field("Area","Square metre",971,1118,393,100);
                Field("Finished","Component Finished Weight",675,869,393,98);
                Field("Location","Location",675,790,443,245);
                Field("MaterialSpec","Material Spec",675,790,472,245);

                building = 1;
                Field("Commodity","Commodity Name",55,223,16,178);
                Field("Hsn","HSN No. *",611,766,16,162);
                Field("Duty","Excise Duty",55,223,44,178);
                Field("Tax","Tax",611,766,44,162);
                Field("Ledger","Account Ledger",55,223,72,115);
                Field("LedgerName","",0,340,72,272);
                SmallButton("F1",620,71,45,delegate { Lookup("Ledger"); });
                Field("Center","Cost Center",55,223,100,272);
                LabelAt("Location",130,143,136,true);
                allLocations = Place(new CheckBox { Text="Select All", Font=Face(12,true), ForeColor=app.Accent },362,143,140);
                string[] names = { "Sl. No.", "Location Name", "Applicable" };
                int[] lefts = { 130,194,480,601 };
                for(int i=0;i<3;i++)
                {
                    var head = LabelAt(names[i],lefts[i],173,lefts[i+1]-lefts[i]-1);
                    head.TextAlign = ContentAlignment.MiddleCenter; head.BackColor = app.Deep; head.ForeColor = Color.White;
                }
                LabelAt("1",130,201,60).TextAlign = ContentAlignment.MiddleCenter;
                LabelAt("TEKNOVATE-PILLAIPAKKAM",195,201,282).TextAlign = ContentAlignment.MiddleCenter;
                Tick("Applicable","",480,201,120);
                var applies = (CheckBox)inputs["Applicable"];
                allLocations.CheckedChanged += delegate { applies.Checked = allLocations.Checked; };
                applies.CheckedChanged += delegate { allLocations.Checked = applies.Checked; };

                building = 2;
                Field("Watts","Watts",18,139,16,110);
                Field("Voltage","Voltage",365,568,16,120);
                Field("Class","Class",18,139,48,110);
                Field("Classification","Classification",365,568,48,135);
                Field("SpecColour","Colour",18,139,80,110);
                Field("Pieces","No. of Pieces in a Bag",815,1022,23,163);
                Field("Bags","No. of Bags in a Bin",815,1022,60,163);
                Field("Box","Carton box / bin size",815,1022,97,163);
                Field("Layers","No. of Layers (Pad/Box)",815,1022,134,163);
                Field("Cover","P.E. Cover Size",815,1022,171,163);
                Field("Other","Other Requirements",815,1022,208,163);
                Field("Make","Make",815,1022,245,163);
                if (Part.KeysList.Any(k => !inputs.ContainsKey(k))) throw new InvalidOperationException("Incomplete item layout.");
            }

            private void BrowseFile()
            {
                using (var f = new OpenFileDialog { Title = "Choose a filename only • No file is uploaded", CheckFileExists = true })
                    if (f.ShowDialog(app) == DialogResult.OK) inputs["Attachment"].Text = f.SafeFileName;
            }

            private void Lookup(string k)
            {
                var values = app.parts.Where(p => p[k] != "").GroupBy(p => p[k],StringComparer.OrdinalIgnoreCase)
                    .Select(g => g.First()).OrderBy(p => p[k]).ToList();
                if (values.Count == 0)
                {
                    MessageBox.Show(app,"No saved values yet. Enter a value directly in the field.","Offline lookup");
                    inputs[k].Focus(); return;
                }
                using (var dialog = app.Dialog(k == "Main" ? "Main Group" : "Account Ledger",325))
                {
                    var rows = Put(dialog,new ListBox { Font = Face(14), BackColor = app.Surface, ForeColor = app.Ink },15,15,424,235);
                    foreach (var p in values) rows.Items.Add(k == "Main" ? p[k] : p[k] + "    " + p["LedgerName"]);
                    rows.SelectedIndex = 0;
                    rows.DoubleClick += delegate { dialog.DialogResult = DialogResult.OK; };
                    dialog.AcceptButton = app.ActionButton(dialog,"Select",319,265,120,39,delegate { dialog.DialogResult = DialogResult.OK; },true);
                    dialog.CancelButton = app.ActionButton(dialog,"Cancel",183,265,120,39,dialog.Close);
                    if (dialog.ShowDialog(app) == DialogResult.OK && rows.SelectedIndex >= 0)
                    {
                        var selected = values[rows.SelectedIndex];
                        inputs[k].Text = selected[k];
                        if (k == "Ledger") inputs["LedgerName"].Text = selected["LedgerName"];
                    }
                }
            }

            private string ValueOf(string k)
            {
                if (k == "Sheet") return cut.Checked ? "Cut Bit" : blank.Checked ? "Blank" : "";
                var tick = inputs[k] as CheckBox;
                if (tick != null) return (k == "Active" ? !tick.Checked : tick.Checked) ? "Yes" : "No";
                if (k == "DrawingDate")
                {
                    var date = (DateTimePicker)inputs[k];
                    return date.Checked ? date.Value.ToString("dd/MM/yyyy",CultureInfo.InvariantCulture) : "";
                }
                return inputs[k].Text;
            }

            private void SetValue(string k,string value)
            {
                if (k == "Sheet") { cut.Checked = value == "Cut Bit"; blank.Checked = value == "Blank"; return; }
                var tick = inputs[k] as CheckBox;
                if (tick != null) { tick.Checked = k == "Active" ? value == "No" : value == "Yes"; return; }
                if (k == "DrawingDate")
                {
                    var date = (DateTimePicker)inputs[k];
                    DateTime parsed;
                    bool known = DateTime.TryParseExact(value,"dd/MM/yyyy",CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed)
                        && parsed >= date.MinDate && parsed <= date.MaxDate;
                    date.Value = known ? parsed : DateTime.Today;
                    date.Checked = known; return;
                }
                inputs[k].Text = value;
            }

            private void AddField(string spec, int index)
            {
                string[] pair = spec.Split(':'); string k = pair[0];
                sections[k] = index;
                string[] choices = null;
                if (Part.Flags.Contains(k)) choices = new[] { "Yes", "No" };
                switch (k)
                {
                    case "Uom": case "Purchase": choices = app.units.Keys.ToArray(); break;
                    case "Category": choices = new[] { "Raw Material", "Finished Goods", "Semi Finished", "Consumables" }; break;
                    case "Model": choices = new[] { "Yes", "No" }; break;
                    case "Type": choices = new[] { "Runner", "Repeater", "Stranger", "Mould", "Hose", "Cutting" }; break;
                    case "Grade": case "Standard": choices = app.parts.Select(p => p[k]).Where(t => t != "").Distinct().ToArray(); break;
                    case "Material": choices = new[] { "Metal", "Plastic" }; break;
                    case "Shape": choices = new[] { "Sheet/Plate/Flat", "Solid Round", "Round Tube", "Rectangular Tube",
                        "Square Bar", "Square Tube", "Angles", "Hexagonal Bar", "Perforated Sheet" }; break;
                    case "Conversion": choices = new[] { "Direct", "Converted" }; break;
                    case "Sales": choices = new[] { "NPD", "Regular", "Discrete" }; break;
                    case "Classification": choices = new[] { "A","B","C","D" }; break;
                }
                Control input;
                if (k == "DrawingDate") input = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", ShowCheckBox = true, Checked = false };
                else if (choices != null)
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
                input.AccessibleName = pair[1]; input.Font = Face(12);
                if (input is TextBox && Part.Numbers.Contains(k)) ((TextBox)input).TextAlign = HorizontalAlignment.Right;
                input.BackColor = app.Paper; input.ForeColor = app.Ink;
                inputs[k] = input;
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
                note.ForeColor = app.Muted; note.Text = "* Required    ·    Ctrl+S to submit";
                Arrange();
            }

            internal Dictionary<string,string> Draft()
            {
                var d = new Dictionary<string,string> { { "filter", query.Text }, { "status", status.SelectedIndex.ToString() },
                    { "order", order }, { "desc", descending.ToString() } };
                if (editing)
                {
                    d["edit"] = current == null ? "" : current["Code"]; d["section"] = section.ToString();
                    foreach (var pair in inputs) d[pair.Key] = ValueOf(pair.Key);
                }
                return d;
            }

            private void Edit(Part row, Dictionary<string,string> draft)
            {
                current = row; editing = true;
                initial = row ?? new Part();
                if (row == null)
                {
                    initial["Inspection"] = initial["Valuation"] = initial["Model"] = "Yes";
                    initial["Serial"] = "No";
                    foreach (string k in new[] { "Cost","Reorder","Order","Landing","Area","Finished","Watts","Voltage" })
                        initial[k] = "0.00";
                }
                foreach (string k in Part.KeysList) SetValue(k,initial[k]);
                initial = Read();
                if (draft != null) foreach (string k in Part.KeysList) SetValue(k,draft[k]);
                ((TextBox)inputs["Code"]).ReadOnly = row != null;
                save.Text = "Submit"; header.Visible = false;
                list.Visible = false; form.Visible = true;
                SelectSection(0); header.Invalidate();
                inputs[row == null ? "Main" : "Name"].Focus();
            }

            private Part Read()
            {
                var p = new Part();
                foreach (var pair in inputs) p[pair.Key] = ValueOf(pair.Key).Trim();
                return p;
            }

            private void Cancel()
            {
                if (inputs.Keys.Any(k => ValueOf(k) != initial[k]) &&
                    MessageBox.Show(app, "Discard changes to this item?", "Item Details", MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                ShowList();
            }

            private void ShowList()
            {
                editing = false; current = null; form.Visible = false; header.Visible = true; list.Visible = true;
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
                if (editing && key == Keys.F1 && section < 2) { Lookup(section == 0 ? "Main" : "Ledger"); return true; }
                if (editing && key == (Keys.Control | Keys.S)) { Save(); return true; }
                if (editing && key == Keys.Escape) { Cancel(); return true; }
                if (!editing && key == (Keys.Control | Keys.N)) { Edit(null,null); return true; }
                if (!editing && key == (Keys.Control | Keys.F)) { query.Focus(); query.SelectAll(); return true; }
                return base.ProcessCmdKey(ref msg,key);
            }
        }
    }
}
