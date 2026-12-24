using System;
using System.Drawing;
using System.Windows.Forms;

namespace SWOT_MFG
{
    // Standalone fixture. Not compiled into ISmart and never accesses a database.
    internal static class ThemeCheck
    {
        [STAThread]
        private static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            string mode = (Environment.GetEnvironmentVariable("ISMART_THEME") ?? "Teal").Trim().ToUpperInvariant();
            bool classic = mode == "CLASSIC" || mode == "OFF" || SystemInformation.HighContrast;
            bool check = args.Length > 0 && args[0] == "--check";
            ErpAppearance.Install();
            ErpAppearance.Install();
            int result = 2;
            using (var f = new Form { Text="ISmart V9    /    UI check    /    " + mode, ClientSize=new Size(800,470),
                StartPosition=FormStartPosition.CenterScreen, Font=new Font("Segoe UI",10), BackColor=Color.FromArgb(228,238,250) })
            using (var timer = new Timer { Interval=450 })
            {
                var title = new Label { Text="Purchase   /   Item Details", AutoSize=true, Location=new Point(20,16),
                    Font=new Font("Segoe UI",14,FontStyle.Bold) };
                var tabs = new TabControl { Bounds=new Rectangle(20,58,760,338) };
                tabs.TabPages.Add("Item Details");
                tabs.TabPages.Add("Commercial && Tax");
                tabs.TabPages.Add("Specification");
                var page = tabs.TabPages[0];
                page.BackColor = Color.FromArgb(228,238,250);
                var code = new TextBox { Bounds=new Rectangle(24,47,142,28), Text="RM-001",ReadOnly=true };
                var name = new TextBox { Bounds=new Rectangle(190,47,300,28), Text="Steel sheet" };
                var unit = new ComboBox { Bounds=new Rectangle(514,47,92,28),DropDownStyle=ComboBoxStyle.DropDownList };
                unit.Items.AddRange(new object[] { "KG","NOS" }); unit.SelectedIndex=0;
                var flag = new Label { Text="Pending", ForeColor=Color.Maroon, AutoSize=true, Location=new Point(632,50) };
                var grid = new DataGridView { Bounds=new Rectangle(24,96,702,182), ReadOnly=true, RowHeadersVisible=false,
                    ColumnHeadersHeight=35, AllowUserToAddRows=false, AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,
                    SelectionMode=DataGridViewSelectionMode.FullRowSelect };
                grid.RowTemplate.Height=33;
                grid.Columns.Add("Code","Item code"); grid.Columns.Add("Description","Item name"); grid.Columns.Add("Unit","UOM");
                grid.Rows.Add("RM-001","Steel sheet","KG"); grid.Rows.Add("FG-002","Guide roller","NOS");
                grid.Rows.Add("RM-003","Round bar","KG"); grid.Rows.Add("FG-004","Drive shaft","NOS");
                grid.Rows[2].Cells[1].Style.BackColor=Color.LightYellow;
                var submit=new Button { Text="&Submit",Bounds=new Rectangle(554,411,108,36),Tag="original" };
                var cancel=new Button { Text="&Cancel",Bounds=new Rectangle(670,411,110,36) };
                var note=new Label { Text="Visual test only. No ERP data is loaded.",Bounds=new Rectangle(20,414,520,32) };
                var marker=new Panel { BackColor=Color.Crimson, Bounds=new Rectangle(0,0,3,24) };
                page.Controls.AddRange(new Control[] { new Label { Text="Code", Location=new Point(23,18) },
                    new Label { Text="Item name", Location=new Point(189,18) }, new Label { Text="UOM", Location=new Point(513,18) },
                    code,name,unit,flag,grid,marker });
                f.Controls.AddRange(new Control[] { title,tabs,submit,cancel,note });
                f.AcceptButton=submit; f.CancelButton=cancel;
                int clicks=0, phase=0;
                submit.Click+=delegate { clicks++; note.Text="Submit click received. This visual check does not save data."; };
                cancel.Click+=delegate { f.Close(); };
                Rectangle before=submit.Bounds;
                var late=new Button { Text="&Update",Bounds=new Rectangle(399,411,126,36) };
                f.Shown+=delegate { timer.Start(); };
                timer.Tick+=delegate
                {
                    if (phase++ == 0) { f.Controls.Add(late); return; }
                    timer.Stop();
                    bool ok=submit.Enabled && submit.Text=="&Submit" && (string)submit.Tag=="original" &&
                        code.ReadOnly && name.Text=="Steel sheet" && unit.SelectedIndex==0 && grid.Rows.Count==4 &&
                        grid.Rows[2].Cells[1].Style.BackColor==Color.LightYellow && flag.ForeColor==Color.Maroon &&
                        marker.BackColor==Color.Crimson && f.AcceptButton==submit && f.CancelButton==cancel &&
                        submit.Bounds==before;
                    if (classic) ok=ok && submit.FlatStyle==FlatStyle.Standard && late.FlatStyle==FlatStyle.Standard;
                    else ok=ok && submit.FlatStyle==FlatStyle.Flat && late.FlatStyle==FlatStyle.Flat &&
                        submit.BackColor==late.BackColor && !grid.EnableHeadersVisualStyles;
                    if (check)
                    {
                        submit.PerformClick(); ok=ok && clicks==1;
                        result=ok ? 0 : 1;
                        Console.WriteLine(mode + (ok ? " passed" : " failed"));
                        f.Close();
                    }
                    else
                    {
                        result=0;
                        note.Text=ok ? "UI check passed. Try the fields and buttons." : "UI check failed. Review before deployment.";
                    }
                };
                Application.Run(f);
            }
            return result;
        }
    }
}
