using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmPurchaseCutomizeReportMDI : Form
    {
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        SWOTCommon SW = new SWOTCommon();
        //**//Transaction Screens//**//
        FrmReport Report = new FrmReport();
        FrmRecInsp ReceiveInsp = new FrmRecInsp();
        FrmOTAllocation OTAllocation = new FrmOTAllocation();
        FrmOTEstimation OTEstimation = new FrmOTEstimation();
        FrmAttendance AttendanceTemp = new FrmAttendance();

        public FrmPurchaseCutomizeReportMDI()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
            Report.Hide();
            ReceiveInsp.Hide();
            OTAllocation.Hide();
            OTEstimation.Hide();
            AttendanceTemp.Hide();
        }

        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
   int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet)
        {
            MdlAuto.StrReportVar = ReportVar;
            MdlAuto.StrTbName = TbName;
            MdlAuto.StrRptName = RptName;
            MdlAuto.StrRptName1 = RptName1;
            MdlAuto.StrKeyFld = KeyFld;
            MdlAuto.StrKeyFldDescription = KeyFldDescription;
            MdlAuto.StrKeyName = KeyName;
            MdlAuto.StrKeyNameDescription = KeyNameDescription;
            MdlAuto.intKeyType = KeyType;
            MdlAuto.StrDateFld = DateFld;
            MdlAuto.intOptDt = OptDt;
            MdlAuto.intOptBas = OptBas;
            MdlAuto.intDiffRpt = DiffRpt;
            MdlAuto.strBaseFld = BaseFld;
            MdlAuto.strBaseDescription = BaseDescription;
            MdlAuto.strBaseName = BaseName;
            MdlAuto.strBaseNamedescription = BaseNamedescription;
            MdlAuto.intBaseType = BaseType;
            MdlAuto.Strtitle = Rpttitle;
            MdlAuto.intOptBet = OptBet;
        }

        private void FrmAdminMDInew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                foreach (Control ReportControls in this.splitContainer1.Panel2.Controls)
                {
                    if (ReportControls.Name == "FrmReport")
                    {
                        this.splitContainer1.Panel2.Controls.Clear();
                    }
                }
                e.Cancel = true;
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAdminMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Customized Report -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnAvg.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
            
        }

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnAvg.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnAvg.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnAvg.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnAvg.Tabs[i].Groups[0].Items[j].Visible = false;

                    }
                    else if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnAvg.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoice")
                    //{
                    //    SW.SplitbuttonVisibleFalse(RbtnInvoice);
                    //}
                    //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnSplitInvoicePadma")
                    //{
                    //    SW.SplitbuttonVisibleFalse(RbtnSplitInvoicePadma);
                    //}
                    
                    
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Marketing", "");
            for (int i = 0; i <= RbnAvg.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnAvg.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnAvg.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnAvg.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {

                    }
                    else if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnAvg.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnAvg.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoice")
                    //{
                    //    SW.SplitbuttonVisibleTrue(RbtnInvoice, Dt);
                    //}
                    //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnSplitInvoicePadma")
                    //{
                    //    SW.SplitbuttonVisibleTrue(RbtnSplitInvoicePadma, Dt);
                    //}


                }
            }
        }


        private void LoadIcons()
        {
            try
            {
                string aPath = null;
                string aName = null;

                aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

                aPath = System.IO.Path.GetDirectoryName(aName);
                aName = aPath.Replace("\\bin\\Debug", "\\Resources\\MenuIcons\\");
                aPath = aName;
                //*** Loading Master Tab Icons
                for (int i = 0; i <= RbnAvg.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnAvg.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnAvg.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
                        {
                            try
                            {
                                string name = RbnAvg.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnAvg.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                                //Do Nothing
                            }
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void RgrpOrderProcessMaster_DialogLauncherClick(object sender, EventArgs e)
        {

        }

        //private void RbtnRoleMaster_Click(object sender, EventArgs e)
        //{
        //    ControlsMin();
        //    UserRoleMaster Role = new UserRoleMaster();
        //    splitContainer1.Panel2.Controls.Clear();
        //    Role.TopLevel = false;
        //    Role.Parent = this.splitContainer1.Panel2;
        //    Role.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(Role);
        //    Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
        //    Role.WindowState = FormWindowState.Normal;
        //    Role.StartPosition = FormStartPosition.CenterParent;
        //    Role.Show();
        //    Role.BringToFront();
        //}

        //private void RBtnUserCreation_Click(object sender, EventArgs e)
        //{
        //    ControlsMin();
        //    UserRights Role = new UserRights();
        //    splitContainer1.Panel2.Controls.Clear();
        //    Role.TopLevel = false;
        //    Role.Parent = this.splitContainer1.Panel2;
        //    Role.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(Role);
        //    Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
        //    Role.WindowState = FormWindowState.Normal;
        //    Role.StartPosition = FormStartPosition.CenterParent;
        //    Role.Show();
        //    Role.BringToFront();
        //}

        //private void RBTNModuleDetails_Click(object sender, EventArgs e)
        //{
        //    ControlsMin();
        //    FrmMayaModules Role = new FrmMayaModules();
        //    splitContainer1.Panel2.Controls.Clear();
        //    Role.TopLevel = false;
        //    Role.Parent = this.splitContainer1.Panel2;
        //    Role.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(Role);
        //    Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
        //    Role.WindowState = FormWindowState.Normal;
        //    Role.StartPosition = FormStartPosition.CenterParent;
        //    Role.Show();
        //    Role.BringToFront();
        //}

        //private void ribbonButton1_Click(object sender, EventArgs e)
        //{
        //    ControlsMin();
        //    Form1 Role = new Form1();
        //    splitContainer1.Panel2.Controls.Clear();
        //    Role.TopLevel = false;
        //    Role.Parent = this.splitContainer1.Panel2;
        //    Role.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(Role);
        //    Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
        //    Role.WindowState = FormWindowState.Normal;
        //    Role.StartPosition = FormStartPosition.CenterParent;
        //    Role.Show();
        //    Role.BringToFront();
        //}

        //private void Rbtninvoicesetting_Click(object sender, EventArgs e)
        //{
        //    //ControlsMin();
        //    //InvoiceSettingScreen invoicesetting = new InvoiceSettingScreen();
        //    //splitContainer1.Panel2.Controls.Clear();
        //    //invoicesetting.TopLevel = false;
        //    //invoicesetting.Parent = this.splitContainer1.Panel2;
        //    //invoicesetting.Dock = DockStyle.None;
        //    //splitContainer1.Panel2.Controls.Add(invoicesetting);
        //    //invoicesetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(invoicesetting.Width)) / 2), 0);
        //    //invoicesetting.WindowState = FormWindowState.Normal;
        //    //invoicesetting.StartPosition = FormStartPosition.CenterParent;
        //    //invoicesetting.Show();
        //    //invoicesetting.BringToFront();
        //}

        //private void RbnbtnSettingScreen_Click(object sender, EventArgs e)
        //{
        //    //ControlsMin();
        //    //FrmSettingScreen Role = new FrmSettingScreen();
        //    //splitContainer1.Panel2.Controls.Clear();
        //    //Role.TopLevel = false;
        //    //Role.Parent = this.splitContainer1.Panel2;
        //    //Role.Dock = DockStyle.None;
        //    //splitContainer1.Panel2.Controls.Add(Role);
        //    //Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
        //    //Role.WindowState = FormWindowState.Normal;
        //    //Role.StartPosition = FormStartPosition.CenterParent;
        //    //Role.Show();
        //    //Role.BringToFront();    
        //    ControlsMin();
        //    InvoiceSettingScreen invoicesetting = new InvoiceSettingScreen();
        //    splitContainer1.Panel2.Controls.Clear();
        //    invoicesetting.TopLevel = false;
        //    invoicesetting.Parent = this.splitContainer1.Panel2;
        //    invoicesetting.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(invoicesetting);
        //    invoicesetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(invoicesetting.Width)) / 2), 0);
        //    invoicesetting.WindowState = FormWindowState.Normal;
        //    invoicesetting.StartPosition = FormStartPosition.CenterParent;
        //    invoicesetting.Show();
        //    invoicesetting.BringToFront();
        //}

        //private void RbnQuality_RibbonEvent(object sender, C1.Win.C1Ribbon.RibbonEventArgs e)
        //{

        //}

        //private void RbtnInvoceAsnNoReport_Click(object sender, EventArgs e)
        //{
        //    InvoiceAsnUpload AsnUpload = new InvoiceAsnUpload();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    AsnUpload.TopLevel = false;
        //    AsnUpload.Parent = this.splitContainer1.Panel2;
        //    AsnUpload.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(AsnUpload);
        //    AsnUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AsnUpload.Width)) / 2), 0);
        //    AsnUpload.WindowState = FormWindowState.Normal;
        //    AsnUpload.Show();
        //    AsnUpload.BringToFront();
        //}

        //private void RbtnInvoiceBillSystem_Click(object sender, EventArgs e)
        //{
        //    InvoiceBillSystemReport InvoiceItemGraph = new InvoiceBillSystemReport();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    InvoiceItemGraph.TopLevel = false;
        //    InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
        //    InvoiceItemGraph.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
        //    InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
        //    InvoiceItemGraph.WindowState = FormWindowState.Normal;
        //    InvoiceItemGraph.Show();
        //    InvoiceItemGraph.BringToFront();
        //}

        //private void RbtnCustomerReceipt_Click(object sender, EventArgs e)
        //{

        //    CustReceiptRpt CustReceiptRpt = new CustReceiptRpt();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    CustReceiptRpt.TopLevel = false;
        //    CustReceiptRpt.Parent = this.splitContainer1.Panel2;
        //    CustReceiptRpt.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(CustReceiptRpt);
        //    CustReceiptRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustReceiptRpt.Width)) / 2), 0);
        //    CustReceiptRpt.WindowState = FormWindowState.Normal;
        //    CustReceiptRpt.Show();
        //    CustReceiptRpt.BringToFront();
        //}

        //private void RbtnInvoiceAutoRpt_Click(object sender, EventArgs e)
        //{
        //    InvoiceAutoGenRpt InvoiceItemGraph = new InvoiceAutoGenRpt();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    InvoiceItemGraph.TopLevel = false;
        //    InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
        //    InvoiceItemGraph.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
        //    InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
        //    InvoiceItemGraph.WindowState = FormWindowState.Normal;
        //    InvoiceItemGraph.Show();
        //    InvoiceItemGraph.BringToFront();
        //}

        private void RbtnAverage_Click(object sender, EventArgs e)
        {
            PoRateAverage InvoiceAverage = new PoRateAverage();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceAverage.TopLevel = false;
            InvoiceAverage.Parent = this.splitContainer1.Panel2;
            InvoiceAverage.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceAverage);
            InvoiceAverage.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceAverage.Width)) / 2), 0);
            InvoiceAverage.WindowState = FormWindowState.Normal;
            InvoiceAverage.Show();
            InvoiceAverage.BringToFront();
        }      
    }
}
