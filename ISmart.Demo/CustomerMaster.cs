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
        private List<Customer> customers = new List<Customer>();

        private static bool IsCustomer(string[] info)
        {
            return String.Equals(info[3], "Sales/Master/frmCustomer.designer.cs", StringComparison.OrdinalIgnoreCase);
        }

        // Offline fields follow Sales/Master/frmCustomer and its four inner tabs.
        private sealed class Customer
        {
            internal static readonly string[] Tabs = { "General", "Other", "Contact Details", "Transport Details" };
            internal static readonly string[] Contacts = { "Contact person", "Department name", "Designation", "Email ID", "Phone no.", "Extension", "Mobile no.", "Fax no.", "Dept. code" };
            internal static readonly string[] Copies = { "Copy name" };
            internal static readonly string[] Address = "Address1 Address2 City State Country Pin Phone Mobile Fax Email".Split(' ');
            internal static readonly string[] Groups = {
                "0|Customer|Code:Customer code *|Name:Customer name *|Branch:Branch|Short:Short name|Kind:Customer type|Dealer:Dealer type|Vertical:Business vertical *|Status:Status *",
                "0|Office|OfficeAddress1:Address|OfficeAddress2:Address line 2|OfficeState:State *|OfficeCity:City *|OfficePin:PIN code|OfficeCountry:Country|OfficePhone:Office phone|OfficeFax:Fax|OfficeEmail:Email|OfficeMobile:Mobile no.",
                "0|Factory|FactoryAddress1:Address|FactoryAddress2:Address line 2|FactoryState:State|FactoryCity:City|FactoryPin:PIN code|FactoryCountry:Country|FactoryPhone:Factory phone|FactoryFax:Fax|FactoryEmail:Email|FactoryMobile:Mobile no.|BillLock:Bill lock|LockType:Bill lock type",
                "1|Tax|Vendor:Vendor code|Tin:TIN no.|Cst:CST no.|Ecc:ECC no.|Cin:CIN no.|Pan:PAN no.|Service:Service tax no.|Commission:Commissionerate|Range:Range|Division:Division|Type:Type|Profit:Affected by P/L|Statutory:Statutory form",
                "1|GST details|GstType:GSTIN type *|Gstin:GSTIN|Arn:ARN no.|Gst:GST|Ledger:Account ledger|LedgerName:Ledger name",
                "1|Banker & credit days|Bank:Banker|Account:Account no.|Mode:Payment mode|Days:Credit days|Limit:Credit limit",
                "1|Applicable taxes|TdsOn:TDS applicable|Tds:TDS|TdsRate:TDS %|TdsLimit:TDS limit|TcsOn:TCS applicable|Tcs:TCS|TcsRate:TCS %|TcsLimit:TCS limit",
                "1|Types|TaxKind:Customer type|Refund:Claim refund flag|Supply:Supply type|Distance:Distance",
                "3|Transport details|Transporter:E-way transporter|TransportName:Transporter ID / name|TransportNo:Transporter no.|Vehicle:Vehicle no.|Km:Approx. distance"
            };
            internal static readonly string[] Fields = Groups.SelectMany(g => g.Split('|').Skip(2)).Select(f => f.Split(':')[0]).ToArray();
            internal static readonly Dictionary<string,string> Choices = new Dictionary<string,string> {
                {"Kind","CUSTOMER|TEMPORARY|SEZ"}, {"Dealer","DIRECT DEALER|SUB DEALER"}, {"Status","Active|InActive"},
                {"LockType","Lock|UnLock"}, {"Supply","B2B|SEZWP|SEZWOP|EXPWP|EXPWOP|DEXP"},
                {"Refund","Y|N"}, {"TaxKind","UIN|Composition"}, {"GstType","Register|UnRegister"},
                {"Mode","DD|Cash|Cheque|NEFT"}, {"Statutory","C-Form|F-Form"}, {"Profit","Yes|No"},
                {"Type","Manufacturing|Dealer|1st Stage Dealer|2nd Stage Dealer|Labour Bill|Service Provider"}
            };
            internal readonly Dictionary<string,string> Data = Fields.ToDictionary(k=>k,k=>"");
            internal readonly List<string[]> People = new List<string[]>(), Invoices = new List<string[]>();
            internal Customer()
            {
                Data["Status"] = "Active"; Data["Kind"] = "CUSTOMER";
                Data["TdsOn"] = Data["TcsOn"] = Data["BillLock"] = "No";
            }
            internal static Customer Sample(string code,string name,string city)
            {
                var c = new Customer();
                c.Data["Code"] = code; c.Data["Name"] = name; c.Data["OfficeCity"] = city;
                c.Data["OfficeState"] = "Tamil Nadu"; c.Data["OfficeCountry"] = "India";
                c.Data["Vertical"] = "Manufacturing"; c.Data["GstType"] = "UnRegister";
                c.Invoices.Add(new[] { "Original for recipient" });
                return c;
            }

            internal static bool EmailOK(string s)
            {
                if (s == "") return true;
                int at = s.IndexOf('@'), dot = s.LastIndexOf('.');
                return !s.Any(Char.IsWhiteSpace) && at > 0 && at == s.LastIndexOf('@') && dot > at+1 && dot < s.Length-1;
            }

            internal string Check(out string key)
            {
                foreach (string k in "Code Name OfficeState Vertical Status OfficeCity GstType".Split(' '))
                    if (String.IsNullOrWhiteSpace(Data[k])) { key=k; return "Complete the required field."; }
                foreach (var entry in Choices)
                    if (Data[entry.Key] != "" && !entry.Value.Split('|').Contains(Data[entry.Key]))
                    { key=entry.Key; return "Choose a listed value."; }
                key="Gstin";
                if ((Data["GstType"]=="Register" || Data[key]!="") &&
                    (Data[key].Length!=15 || !Data[key].All(Char.IsLetterOrDigit))) return "Enter a 15-character GSTIN.";
                foreach (string k in new[] { "OfficeEmail","FactoryEmail" })
                    if (!EmailOK(Data[k])) { key=k; return "Check the email address."; }
                foreach (string k in "Days Limit TdsRate TcsRate TdsLimit TcsLimit Distance Km".Split(' '))
                {
                    decimal value;
                    if (Data[k]!="" && (!Decimal.TryParse(Data[k],NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out value)
                        || value<0 || (k=="Days" && value!=Decimal.Truncate(value)) || (k.EndsWith("Rate") && value>100)))
                    { key=k; return "Check the numeric value."; }
                }
                key="People";
                if (People.Any(p=>p[0]=="" || !EmailOK(p[3]))) return "Check contact names and emails.";
                key="Invoices";
                if (Invoices.Any(p=>p[0]=="")) return "Enter a copy name.";
                key=""; return null;
            }

            // The same XML representation is used for draft recovery and local snapshots.
            internal XmlElement Element(XmlDocument doc)
            {
                var node = doc.CreateElement("customer");
                foreach (var p in Data) if (p.Value!="") node.SetAttribute(p.Key,p.Value);
                foreach (var group in new[] { People, Invoices })
                    foreach (var row in group)
                    {
                        var child = doc.CreateElement(group==People ? "contact" : "copy");
                        for (int i=0;i<row.Length;i++) child.SetAttribute("v"+i,row[i]);
                        node.AppendChild(child);
                    }
                return node;
            }

            internal static Customer Parse(XmlElement node)
            {
                var c = new Customer();
                foreach (string k in Fields) c.Data[k]=node.GetAttribute(k);
                foreach (XmlNode child in node.ChildNodes)
                {
                    if (child.Name!="contact" && child.Name!="copy") throw new InvalidDataException("Unknown customer row.");
                    bool person=child.Name=="contact";
                    var row = Enumerable.Range(0,person ? Contacts.Length : 1).Select(i=>((XmlElement)child).GetAttribute("v"+i)).ToArray();
                    (person ? c.People : c.Invoices).Add(row);
                }
                return c;
            }
            internal string Xml() { return Element(new XmlDocument()).OuterXml; }
        }

        private static void ReadCustomer(XmlReader reader,List<Customer> list)
        {
            var doc = new XmlDocument { XmlResolver = null };
            var c = Customer.Parse((XmlElement)doc.ReadNode(reader));
            string key;
            if (c.Check(out key)!=null || c.Data.Values.Any(s=>s.Length>200) ||
                list.Any(other=>String.Equals(other.Data["Code"],c.Data["Code"],StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("Invalid or duplicate customer.");
            list.Add(c);
        }

        private sealed class CustomerPage : Panel
        {
            private readonly Desk app;
            private readonly Panel register, editor;
            private readonly Panel[] pages = new Panel[4];
            private readonly Button[] tabs = new Button[4];
            private readonly Dictionary<string,Control> inputs = new Dictionary<string,Control>();
            private readonly Dictionary<string,int> sections = new Dictionary<string,int>();
            private readonly Dictionary<string,Label> labels = new Dictionary<string,Label>();
            private readonly List<Label> titles = new List<Label>();
            private readonly DataGridView grid, people, copies;
            private readonly TextBox search;
            private readonly ComboBox status;
            private readonly Label count, hint, heading;
            private readonly Button add, csv, submit, cancel, copy;
            private readonly List<Customer> shown = new List<Customer>();
            private readonly string[] columns = { "Code","Name","OfficeCity","OfficeState","OfficeMobile","Status" };
            private Customer current;
            private int tab, sort;
            private bool editing, reverse;
            private string initial;

            internal CustomerPage(Desk owner, Dictionary<string,string> draft)
            {
                app=owner; Size=app.body.ClientSize; MinimumSize=new Size(590,410);
                BackColor=app.Paper; DoubleBuffered=true;
                register=Put(this,new Panel { BackColor=app.Surface },0,0,Width,Height);
                editor=Put(this,new Panel { BackColor=app.Surface, Visible=false },0,0,Width,Height);
                var banner=Put(register,new Panel { BackColor=app.Deep },0,0,Width,66);
                banner.Anchor=AnchorStyles.Left|AnchorStyles.Right|AnchorStyles.Top;
                banner.Paint+=delegate(object sender,PaintEventArgs e) {
                    if (banner.Width<10) return;
                    using(var brush=new LinearGradientBrush(banner.ClientRectangle,app.Deep,app.Jade,10f))
                    using(var line=new Pen(Color.FromArgb(45,app.Highlight)))
                    {
                        e.Graphics.SmoothingMode=SmoothingMode.AntiAlias;
                        e.Graphics.FillRectangle(brush,banner.ClientRectangle);
                        for(int i=0;i<14;i++) e.Graphics.DrawEllipse(line,banner.Width-310+i*10,-54,200,145);
                    }
                };
                Caption(banner,"MASTERS    /    CUSTOMER",15,6,300,22,11,app.Highlight,true);
                Caption(banner,"Customer Master",14,24,330,35,22,Color.White,true);
                Caption(register,"Search",12,76,57,35,13,app.Muted,true);
                search=Put(register,new TextBox { AccessibleName="Search customers and contacts",Font=Face(15),
                    ForeColor=app.Ink,BackColor=app.Paper },69,83,180,27);
                status=Put(register,new ComboBox { DropDownStyle=ComboBoxStyle.DropDownList, AccessibleName="Customer status",
                    FlatStyle=FlatStyle.Flat,ForeColor=app.Ink,BackColor=app.Paper },0,83,106,25);
                status.Items.AddRange(new[] { "All statuses","Active","InActive" }); status.SelectedIndex=0;
                add=new UnitMaster.UnitButton(app,register,"New customer","save",true,delegate { Edit(null,null); });
                csv=new UnitMaster.UnitButton(app,register,"CSV","export",false,Export);
                grid=Grid(register,new[] { "Code","Customer name","City","State","Mobile","Status" },false);
                grid.Columns[1].FillWeight=180;
                grid.Columns.Add(new DataGridViewButtonColumn { HeaderText="",Text="Edit",UseColumnTextForButtonValue=true,FlatStyle=FlatStyle.Flat,MinimumWidth=55,FillWeight=55 });
                grid.CellContentClick+=delegate(object sender,DataGridViewCellEventArgs e) {
                    if(e.RowIndex>=0 && e.ColumnIndex==columns.Length) Edit(shown[e.RowIndex],null);
                };
                grid.CellDoubleClick+=delegate(object sender,DataGridViewCellEventArgs e) {
                    if(e.RowIndex>=0 && e.ColumnIndex<columns.Length) Edit(shown[e.RowIndex],null);
                };
                grid.ColumnHeaderMouseClick+=delegate(object sender,DataGridViewCellMouseEventArgs e) {
                    if(e.ColumnIndex<0 || e.ColumnIndex>=columns.Length) return;
                    reverse=sort==e.ColumnIndex && !reverse; sort=e.ColumnIndex; Reload();
                };
                count=Caption(register,"",12,0,400,30,13,app.Muted);
                for(int i=0;i<4;i++)
                {
                    int n=i;
                    pages[i]=Put(editor,new Panel { AutoScroll=true,BackColor=app.Surface,Visible=false },0,44,Width,Height-100);
                    tabs[i]=app.ActionButton(editor,Customer.Tabs[i],0,0,130,34,delegate { SelectTab(n); });
                    tabs[i].Font=Face(13,true);
                }
                heading=Caption(editor,"",0,5,240,34,14,app.Accent,true);
                foreach(string group in Customer.Groups)
                {
                    string[] parts=group.Split('|'); int n=Int32.Parse(parts[0]);
                    titles.Add(Caption(pages[n],parts[1],0,0,240,26,14,app.Accent,true));
                    foreach(string f in parts.Skip(2))
                    {
                        var pair=f.Split(':'); string k=pair[0];
                        sections[k]=n;
                        labels[k]=Caption(pages[n],pair[1],0,0,120,24,12,app.Muted,true);
                        Control field;
                        if(Customer.Choices.ContainsKey(k))
                        {
                            var box=new ComboBox { FlatStyle=FlatStyle.Flat,DropDownStyle=ComboBoxStyle.DropDownList };
                            box.Items.Add(""); box.Items.AddRange(Customer.Choices[k].Split('|')); field=box;
                        }
                        else if(k=="BillLock" || k=="TdsOn" || k=="TcsOn") field=new CheckBox { Text="Yes" };
                        else field=new TextBox { BorderStyle=BorderStyle.FixedSingle, MaxLength=200 };
                        field.AccessibleName=pair[1]; field.Font=Face(13); field.ForeColor=app.Ink; field.BackColor=app.Paper;
                        inputs[k]=field; pages[n].Controls.Add(field);
                    }
                }
                copy=app.ActionButton(pages[0],"Copy office address to factory",0,0,245,28,CopyOffice);
                copy.Font=Face(12,true); copy.ForeColor=app.Accent;
                people=Grid(pages[2],Customer.Contacts,true);
                copies=Grid(pages[3],Customer.Copies,true);
                RowTools(pages[2],people,"Contacts",0);
                RowTools(pages[3],copies,"Invoice copies",1);
                submit=new UnitMaster.UnitButton(app,editor,"Submit","save",true,Save);
                cancel=new UnitMaster.UnitButton(app,editor,"Cancel","cancel",false,Cancel);
                hint=Caption(editor,"",10,0,230,42,12,app.Muted);
                if(draft!=null)
                {
                    search.Text=draft["search"]; status.SelectedIndex=Int32.Parse(draft["status"]);
                    sort=Int32.Parse(draft["sort"]); reverse=draft["reverse"]=="True";
                    if(draft.ContainsKey("draft"))
                    {
                        var doc=new XmlDocument { XmlResolver=null }; doc.LoadXml(draft["draft"]);
                        Edit(app.customers.FirstOrDefault(c=>c.Data["Code"]==draft["original"]),Customer.Parse(doc.DocumentElement));
                        SelectTab(Int32.Parse(draft["tab"]));
                    }
                }
                search.TextChanged+=delegate { Reload(); }; status.SelectedIndexChanged+=delegate { Reload(); };
                Resize+=delegate { Arrange(); }; Dock=DockStyle.Fill;
                Arrange(); Reload();
            }

            private DataGridView Grid(Panel parent,string[] names,bool writable)
            {
                var table=new DataGridView { BackgroundColor=app.Surface,BorderStyle=BorderStyle.None,GridColor=app.Paper,
                    AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,EnableHeadersVisualStyles=false,ColumnHeadersHeight=38,
                    ReadOnly=!writable,AllowUserToAddRows=false,AllowUserToDeleteRows=false,RowHeadersVisible=false,MultiSelect=false,
                    SelectionMode=writable ? DataGridViewSelectionMode.CellSelect : DataGridViewSelectionMode.FullRowSelect };
                table.ColumnHeadersDefaultCellStyle.BackColor=table.ColumnHeadersDefaultCellStyle.SelectionBackColor=app.Deep;
                table.ColumnHeadersDefaultCellStyle.ForeColor=table.ColumnHeadersDefaultCellStyle.SelectionForeColor=Color.White;
                table.DefaultCellStyle.BackColor=app.Surface; table.DefaultCellStyle.ForeColor=app.Ink;
                table.DefaultCellStyle.SelectionBackColor=app.Hover; table.DefaultCellStyle.SelectionForeColor=app.Accent;
                table.AlternatingRowsDefaultCellStyle.BackColor=app.Paper; table.RowTemplate.Height=35;
                foreach(string name in names) table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText=name,MinimumWidth=writable ? 118 : 78,
                    SortMode=writable ? DataGridViewColumnSortMode.NotSortable : DataGridViewColumnSortMode.Programmatic });
                parent.Controls.Add(table); return table;
            }

            private readonly Panel[] tools=new Panel[2];
            private void RowTools(Panel parent,DataGridView table,string title,int n)
            {
                var bar=tools[n]=Put(parent,new Panel { BackColor=app.Surface },0,0,535,40);
                Caption(bar,title,0,0,165,36,15,app.Accent,true);
                app.ActionButton(bar,"+  Add row   F3",174,2,151,32,delegate { AddRow(table); },true);
                app.ActionButton(bar,"Remove row   F2",334,2,157,32,delegate { RemoveRow(table); });
                table.KeyDown+=delegate(object sender,KeyEventArgs e) {
                    if(e.KeyCode==Keys.F3 || e.KeyCode==Keys.F2)
                    { e.SuppressKeyPress=true; if(e.KeyCode==Keys.F3) AddRow(table); else RemoveRow(table); }
                };
            }
            private void AddRow(DataGridView table)
            {
                table.EndEdit(); int index=table.Rows.Add();
                table.CurrentCell=table.Rows[index].Cells[0]; table.Focus(); table.BeginEdit(true);
            }
            private void RemoveRow(DataGridView table)
            {
                table.EndEdit();
                if(table.CurrentRow!=null && MessageBox.Show(app,"Remove the selected draft row?","Customer",MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes) table.Rows.RemoveAt(table.CurrentRow.Index);
            }
            private void Arrange()
            {
                int w=Width,h=Height;
                register.Size=editor.Size=ClientSize;
                search.Width=w-445; status.Left=w-366;
                add.SetBounds(w-157,75,144,37); csv.SetBounds(w-247,75,83,37);
                grid.SetBounds(12,122,w-24,h-164); count.SetBounds(12,h-39,w-26,34);
                int tw=Math.Min(160,(w-16)/4);
                for(int i=0;i<4;i++) tabs[i].SetBounds(8+tw*i,5,tw-3,34);
                heading.SetBounds(18+4*tw,5,Math.Max(1,w-30-4*tw),34); heading.Visible=w>840;
                submit.SetBounds(w/2-115,h-44,111,37); cancel.SetBounds(w/2+4,h-44,111,37);
                hint.SetBounds(10,h-49,w/2-132,46);
                if(!editing) return;
                var surface=pages[tab];
                surface.SuspendLayout(); surface.AutoScrollPosition=Point.Empty;
                surface.SetBounds(0,44,w,h-96);
                int usable=w-32-SystemInformation.VerticalScrollBarWidth;
                int cols=usable>=1040 ? 4 : usable>=780 ? 3 : 2;
                int cell=usable/cols, y=0;
                for(int i=0;i<Customer.Groups.Length;i++)
                {
                    string[] group=Customer.Groups[i].Split('|');
                    if(Int32.Parse(group[0])!=tab) continue;
                    titles[i].SetBounds(15,y,240,29);
                    if(group[1]=="Factory") copy.SetBounds(usable-215,y,230,28);
                    y+=33;
                    int j=0;
                    foreach(string f in group.Skip(2))
                    {
                        string k=f.Split(':')[0]; int x=15+j%cols*cell, top=y+j/cols*33;
                        int lw=Math.Min(132,cell*43/100);
                        labels[k].SetBounds(x,top,lw-3,25);
                        inputs[k].SetBounds(x+lw,top,cell-lw-9,26);
                        j++;
                    }
                    y+=((j+cols-1)/cols)*33+6;
                }
                if(tab>=2)
                {
                    tools[tab-2].SetBounds(15,y,usable,40);
                    (tab==2 ? people : copies).SetBounds(15,y+42,usable,Math.Max(125,surface.Height-y-53));
                }
                surface.ResumeLayout(true);
            }
            private void SelectTab(int n)
            {
                tab=n;
                for(int i=0;i<4;i++)
                {
                    pages[i].Visible=i==tab;
                    tabs[i].BackColor=i==tab ? app.Jade : app.Paper;
                    tabs[i].ForeColor=i==tab ? Color.White : app.Ink;
                    tabs[i].FlatAppearance.MouseOverBackColor=i==tab ? app.RailHover : app.Hover;
                }
                hint.ForeColor=app.Muted; hint.Text="Ctrl+S   Submit    ·    Esc   Cancel";
                Arrange();
            }
            private void CopyOffice()
            {
                if(Customer.Address.Any(k=>inputs["Factory"+k].Text!="" && inputs["Factory"+k].Text!=inputs["Office"+k].Text)
                    && MessageBox.Show(app,"Replace the factory address and contact details?","Copy office",MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes) return;
                foreach(string k in Customer.Address) inputs["Factory"+k].Text=inputs["Office"+k].Text;
                hint.Text="Office details copied."; hint.ForeColor=app.Accent;
            }
            private void Edit(Customer customer,Customer draft)
            {
                current=customer; editing=true; register.Visible=false; editor.Visible=true;
                var source=customer ?? new Customer();
                initial=source.Xml();
                var c=draft ?? source;
                heading.Text=current==null ? "New customer" : current.Data["Code"];
                foreach(var pair in inputs)
                {
                    var check=pair.Value as CheckBox;
                    if(check!=null) check.Checked=c.Data[pair.Key]=="Yes";
                    else pair.Value.Text=c.Data[pair.Key];
                }
                ((TextBox)inputs["Code"]).ReadOnly=current!=null;
                people.Rows.Clear(); copies.Rows.Clear();
                foreach(var row in c.People) people.Rows.Add(row.Cast<object>().ToArray());
                foreach(var row in c.Invoices) copies.Rows.Add(row.Cast<object>().ToArray());
                SelectTab(0); inputs[current==null ? "Code" : "Name"].Focus();
            }
            private Customer Read()
            {
                var c=new Customer();
                foreach(var pair in inputs)
                {
                    var check=pair.Value as CheckBox;
                    c.Data[pair.Key]=check==null ? pair.Value.Text.Trim() : check.Checked ? "Yes" : "No";
                }
                foreach(var table in new[] { people,copies })
                {
                    table.EndEdit();
                    foreach(DataGridViewRow row in table.Rows)
                        (table==people ? c.People : c.Invoices).Add(row.Cells.Cast<DataGridViewCell>().Select(cell=>Convert.ToString(cell.Value).Trim()).ToArray());
                }
                return c;
            }
            internal Dictionary<string,string> Draft()
            {
                var d=new Dictionary<string,string> { {"search",search.Text},{"status",status.SelectedIndex.ToString()},
                    {"sort",sort.ToString()},{"reverse",reverse.ToString()} };
                if(editing)
                {
                    d["draft"]=Read().Xml(); d["original"]=current==null ? "" : current.Data["Code"]; d["tab"]=tab.ToString();
                }
                return d;
            }
            private void ShowList()
            {
                editing=false; editor.Visible=false; register.Visible=true; current=null; Reload(); search.Focus();
            }
            private void Cancel()
            {
                if(Read().Xml()!=initial && MessageBox.Show(app,"Discard the customer draft?","Customer Master",
                    MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes) return;
                ShowList();
            }
            private void Save()
            {
                var c=Read(); string key;
                if(current==null) c.Data["Code"]=c.Data["Code"].ToUpperInvariant();
                string problem=c.Check(out key);
                if(problem==null && app.customers.Any(x=>x!=current && String.Equals(x.Data["Code"],c.Data["Code"],StringComparison.OrdinalIgnoreCase)))
                { key="Code"; problem="Customer code already exists."; }
                if(problem!=null)
                {
                    SelectTab(key=="People" ? 2 : key=="Invoices" ? 3 : sections[key]);
                    Control field=tab==2 ? people : key=="Invoices" ? copies : inputs[key];
                    pages[tab].ScrollControlIntoView(field); field.Focus();
                    hint.Text=problem; hint.ForeColor=app.dark ? Color.LightSalmon : Color.Firebrick; return;
                }
                if(current==null) app.customers.Add(c); else app.customers[app.customers.IndexOf(current)]=c;
                search.Clear(); status.SelectedIndex=0; ShowList();
                grid.CurrentCell=grid.Rows[shown.IndexOf(c)].Cells[0];
                count.Text=c.Data["Code"]+" saved for this session. Use Tools to save a snapshot.";
            }
            private void Reload()
            {
                var terms=search.Text.Split(new[] {' '},StringSplitOptions.RemoveEmptyEntries);
                var rows=app.customers.Where(c=>(status.SelectedIndex==0 || c.Data["Status"]==status.Text) &&
                    terms.All(t=>c.Data.Values.Concat(c.People.SelectMany(a=>a)).Any(v=>v.IndexOf(t,StringComparison.OrdinalIgnoreCase)>=0)));
                shown.Clear(); grid.Rows.Clear();
                shown.AddRange(reverse ? rows.OrderByDescending(c=>c.Data[columns[sort]],StringComparer.OrdinalIgnoreCase) :
                    rows.OrderBy(c=>c.Data[columns[sort]],StringComparer.OrdinalIgnoreCase));
                foreach(var c in shown) grid.Rows.Add(columns.Select(k=>(object)c.Data[k]).ToArray());
                for(int i=0;i<columns.Length;i++) grid.Columns[i].HeaderCell.SortGlyphDirection=i!=sort ? SortOrder.None :
                    reverse ? SortOrder.Descending : SortOrder.Ascending;
                csv.Enabled=shown.Count>0;
                count.Text=shown.Count+" of "+app.customers.Count+" customers    ·    Ctrl+F search    ·    Ctrl+N new    ·    Double-click to edit";
            }
            private static string Quote(string s)
            {
                if(s.Length>0 && "=+-@".IndexOf(s[0])>=0) s="'"+s;
                return "\"" + s.Replace("\"","\"\"") + "\"";
            }
            private void Export()
            {
                using(var file=new SaveFileDialog { Filter="CSV (*.csv)|*.csv",FileName="Customers.csv" })
                {
                    if(file.ShowDialog(app)!=DialogResult.OK) return;
                    try
                    {
                        using(var output=new StreamWriter(file.FileName,false,new UTF8Encoding(true)))
                        {
                            output.WriteLine(String.Join(",",columns));
                            foreach(var c in shown) output.WriteLine(String.Join(",",columns.Select(k=>Quote(c.Data[k]))));
                        }
                    }
                    catch(IOException ex) { MessageBox.Show(app,ex.Message,"CSV export"); }
                    catch(UnauthorizedAccessException ex) { MessageBox.Show(app,ex.Message,"CSV export"); }
                }
            }
            protected override bool ProcessCmdKey(ref Message msg,Keys key)
            {
                if(editing && key==(Keys.Control|Keys.S)) { Save(); return true; }
                if(editing && key==Keys.Escape) { Cancel(); return true; }
                if(editing && tab>=2 && (key==Keys.F3 || key==Keys.F2))
                {
                    var table=tab==2 ? people : copies;
                    if(key==Keys.F3) AddRow(table); else RemoveRow(table);
                    return true;
                }
                if(!editing && key==(Keys.Control|Keys.F)) { search.Focus(); search.SelectAll(); return true; }
                if(!editing && key==(Keys.Control|Keys.N)) { Edit(null,null); return true; }
                return base.ProcessCmdKey(ref msg,key);
            }
        }
    }
}
