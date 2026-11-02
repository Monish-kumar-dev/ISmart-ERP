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
    public partial class FrmStoresCustomizedReporttMDI : Form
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

        public FrmStoresCustomizedReporttMDI()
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
            splitContainer1.SplitterDistance = (RbnQuality.Height - 8);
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
            for (int i = 0; i <= RbnQuality.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnQuality.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = false;

                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnBankStatement")
                    {
                        SW.SplitbuttonVisibleFalse(RbtnBankStatement);
                    }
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
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Stores", "");
            for (int i = 0; i <= RbnQuality.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnQuality.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnQuality.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnQuality.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {

                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnQuality.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnQuality.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnBankStatement")
                    {
                        SW.SplitbuttonVisibleTrue(RbtnBankStatement, Dt);
                    }
                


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
                for (int i = 0; i <= RbnQuality.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnQuality.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
                        {
                            try
                            {
                                string name = RbnQuality.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnQuality.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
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

        private void RbtnRoleMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
            UserRoleMaster Role = new UserRoleMaster();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void RBtnUserCreation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            UserRights Role = new UserRights();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void RBTNModuleDetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMayaModules Role = new FrmMayaModules();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            ControlsMin();
            Form1 Role = new Form1();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void Rbtninvoicesetting_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //InvoiceSettingScreen invoicesetting = new InvoiceSettingScreen();
            //splitContainer1.Panel2.Controls.Clear();
            //invoicesetting.TopLevel = false;
            //invoicesetting.Parent = this.splitContainer1.Panel2;
            //invoicesetting.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(invoicesetting);
            //invoicesetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(invoicesetting.Width)) / 2), 0);
            //invoicesetting.WindowState = FormWindowState.Normal;
            //invoicesetting.StartPosition = FormStartPosition.CenterParent;
            //invoicesetting.Show();
            //invoicesetting.BringToFront();
        }

        private void RbnbtnSettingScreen_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmSettingScreen Role = new FrmSettingScreen();
            //splitContainer1.Panel2.Controls.Clear();
            //Role.TopLevel = false;
            //Role.Parent = this.splitContainer1.Panel2;
            //Role.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Role);
            //Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            //Role.WindowState = FormWindowState.Normal;
            //Role.StartPosition = FormStartPosition.CenterParent;
            //Role.Show();
            //Role.BringToFront();    
            ControlsMin();
            InvoiceSettingScreen invoicesetting = new InvoiceSettingScreen();
            splitContainer1.Panel2.Controls.Clear();
            invoicesetting.TopLevel = false;
            invoicesetting.Parent = this.splitContainer1.Panel2;
            invoicesetting.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(invoicesetting);
            invoicesetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(invoicesetting.Width)) / 2), 0);
            invoicesetting.WindowState = FormWindowState.Normal;
            invoicesetting.StartPosition = FormStartPosition.CenterParent;
            invoicesetting.Show();
            invoicesetting.BringToFront();
        }

        private void RbnQuality_RibbonEvent(object sender, C1.Win.C1Ribbon.RibbonEventArgs e)
        {

        }

        private void RbtnInvoceAsnNoReport_Click(object sender, EventArgs e)
        {
            InvoiceAsnUpload AsnUpload = new InvoiceAsnUpload();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AsnUpload.TopLevel = false;
            AsnUpload.Parent = this.splitContainer1.Panel2;
            AsnUpload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AsnUpload);
            AsnUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AsnUpload.Width)) / 2), 0);
            AsnUpload.WindowState = FormWindowState.Normal;
            AsnUpload.Show();
            AsnUpload.BringToFront();
        }

        private void RbtnInvoiceBillSystem_Click(object sender, EventArgs e)
        {
            InvoiceBillSystemReport InvoiceItemGraph = new InvoiceBillSystemReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnCustomerReceipt_Click(object sender, EventArgs e)
        {

            CustReceiptRpt CustReceiptRpt = new CustReceiptRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustReceiptRpt.TopLevel = false;
            CustReceiptRpt.Parent = this.splitContainer1.Panel2;
            CustReceiptRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustReceiptRpt);
            CustReceiptRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustReceiptRpt.Width)) / 2), 0);
            CustReceiptRpt.WindowState = FormWindowState.Normal;
            CustReceiptRpt.Show();
            CustReceiptRpt.BringToFront();
        }

        private void RbtnInvoiceAutoRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnSalesAudit_Click(object sender, EventArgs e)
        {
            PartviceSalesAuditRpt SalesPartvise = new PartviceSalesAuditRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SalesPartvise.TopLevel = false;
            SalesPartvise.Parent = this.splitContainer1.Panel2;
            SalesPartvise.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesPartvise);
            SalesPartvise.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesPartvise.Width)) / 2), 0);
            SalesPartvise.WindowState = FormWindowState.Normal;
            SalesPartvise.Show();
            SalesPartvise.BringToFront();
        }

        private void RbtnDebitTallyReport_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 7;
            FrmRegisterReport MainBrk = new FrmRegisterReport();
            MainBrk.WindowState = FormWindowState.Maximized;
            MainBrk.Show();
            MainBrk.BringToFront(); 
        }

       

        private void RbtnBankStatementCppl_Click(object sender, EventArgs e)
        {
            MdlAuto.BankRptUma = 2;
            FrmBankStockStatement1 InvoiceItemGraph = new FrmBankStockStatement1();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnBankSatementUma_Click(object sender, EventArgs e)
        {
            MdlAuto.BankRptUma = 1;
            FrmBankStockStatement1 InvoiceItemGraph = new FrmBankStockStatement1();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnBankStatementCross_Click(object sender, EventArgs e)
        {
            MdlAuto.BankRptUma = 3;
            FrmBankStockStatement1 InvoiceItemGraph = new FrmBankStockStatement1();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void rbtnstockvaluesreport_Click(object sender, EventArgs e)
        {
            FrmStockValueReportN StockValueRpt = new FrmStockValueReportN();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockValueRpt.TopLevel = false;
            StockValueRpt.Parent = this.splitContainer1.Panel2;
            StockValueRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockValueRpt);
            StockValueRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockValueRpt.Width)) / 2), 0);
            StockValueRpt.WindowState = FormWindowState.Normal;
            StockValueRpt.Show();
            StockValueRpt.BringToFront();
        }

        private void RbtnBankSivasakthi_Click(object sender, EventArgs e)
        {
            MdlAuto.BankRptUma = 4;
            FrmBankStockStatement1 InvoiceItemGraph = new FrmBankStockStatement1();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnDvVSGrnRpt_Click(object sender, EventArgs e)
        {
            FrmScDcVsGrnRptNew ScDcVsGrnRptNew = new FrmScDcVsGrnRptNew(); ;
            splitContainer1.Panel2.Controls.Clear();
            ScDcVsGrnRptNew.TopLevel = false;
            ScDcVsGrnRptNew.Parent = this.splitContainer1.Panel2;
            ScDcVsGrnRptNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScDcVsGrnRptNew);
            ScDcVsGrnRptNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScDcVsGrnRptNew.Width)) / 2), 0);
            ScDcVsGrnRptNew.WindowState = FormWindowState.Normal;
            ScDcVsGrnRptNew.Show();
            ScDcVsGrnRptNew.BringToFront();
        }

        private void RbtnBankRams_Click(object sender, EventArgs e)
        {
            MdlAuto.BankRptUma = 5;
            FrmBankStockStatement1 InvoiceItemGraph = new FrmBankStockStatement1();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnWorkInStock_Click(object sender, EventArgs e)
        {
            FrmWorkInProcessStock WorkInProcessStock = new FrmWorkInProcessStock(); ;
            splitContainer1.Panel2.Controls.Clear();
            WorkInProcessStock.TopLevel = false;
            WorkInProcessStock.Parent = this.splitContainer1.Panel2;
            WorkInProcessStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkInProcessStock);
            WorkInProcessStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkInProcessStock.Width)) / 2), 0);
            WorkInProcessStock.WindowState = FormWindowState.Normal;
            WorkInProcessStock.StartPosition = FormStartPosition.CenterParent;
            WorkInProcessStock.Show();
            WorkInProcessStock.BringToFront(); 
        }

        private void Rbtn_RmStockNew_Click(object sender, EventArgs e)
        {
            FrmRMStock RMStock = new FrmRMStock(); ;
            splitContainer1.Panel2.Controls.Clear();
            RMStock.TopLevel = false;
            RMStock.Parent = this.splitContainer1.Panel2;
            RMStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RMStock);
            RMStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RMStock.Width)) / 2), 0);
            RMStock.WindowState = FormWindowState.Normal;
            RMStock.StartPosition = FormStartPosition.CenterParent;
            RMStock.Show();
            RMStock.BringToFront(); 
        }      
    }
}
