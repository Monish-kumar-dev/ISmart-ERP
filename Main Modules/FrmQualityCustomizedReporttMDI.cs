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
    public partial class FrmQualityCustomizedReporttMDI : Form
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
        SCInspRatingReport ScInspRate = new SCInspRatingReport();
        FrmRepNew RepNew = new FrmRepNew();

        public FrmQualityCustomizedReporttMDI()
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
                    //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoice")
                    //{
                    //    SW.SplitbuttonVisibleFalse(RbtnDefect);
                    //}
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnDefect")
                    {
                        SW.SplitbuttonVisibleFalse(RbtnDefect);
                    }


                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Quality", "");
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
                    //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoice")
                    //{
                    //    SW.SplitbuttonVisibleTrue(RbtnDefect, Dt);
                    //}
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnDefect")
                    {
                        SW.SplitbuttonVisibleTrue(RbtnDefect, Dt);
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

        }

        private void RbtnInvoiceAutoRpt_Click(object sender, EventArgs e)
        {
            InvoiceAutoGenRpt InvoiceItemGraph = new InvoiceAutoGenRpt();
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

        private void RbtnDefectAnalysis_Click(object sender, EventArgs e)
        {
            FrmDefectAnalysis InsPending = new FrmDefectAnalysis(); ;
            splitContainer1.Panel2.Controls.Clear();
            InsPending.TopLevel = false;
            InsPending.Parent = this.splitContainer1.Panel2;
            InsPending.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InsPending);
            InsPending.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InsPending.Width)) / 2), 0);
            InsPending.WindowState = FormWindowState.Normal;
            InsPending.StartPosition = FormStartPosition.CenterParent;
            InsPending.Show();
            InsPending.BringToFront();
        }

        private void RbtnRejectionAnalysis_Click(object sender, EventArgs e)
        {
            FrmRejectionAnalysis InsPending = new FrmRejectionAnalysis(); ;
            splitContainer1.Panel2.Controls.Clear();
            InsPending.TopLevel = false;
            InsPending.Parent = this.splitContainer1.Panel2;
            InsPending.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InsPending);
            InsPending.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InsPending.Width)) / 2), 0);
            InsPending.WindowState = FormWindowState.Normal;
            InsPending.StartPosition = FormStartPosition.CenterParent;
            InsPending.Show();
            InsPending.BringToFront();
        }

        private void Rbtnscinspratingreport_Click(object sender, EventArgs e)
        {

        }

        private void rbtnscinspratingreport_Click_1(object sender, EventArgs e)
        {
            SCInspRatingReport SCInspRating = new SCInspRatingReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCInspRating.TopLevel = false;
            SCInspRating.Parent = this.splitContainer1.Panel2;
            SCInspRating.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCInspRating);
            SCInspRating.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCInspRating.Width)) / 2), 0);
            SCInspRating.WindowState = FormWindowState.Normal;
            SCInspRating.Show();
            SCInspRating.BringToFront();
        }

        private void RbtnScheVsGrn_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SchVsGrn", "ViwSupscheduleAmdRtpNew", "Reports\\SchVsGrnRptNew.rpt", "ItemCode", "Item Code", "Reports\\SchVsGrnRptNew.rpt", "ItemName", "Item Name", 0, "ItemName", 0, 0, 0, "Suppliercode", "Supplier Code", "", "", 0, "Schedule Vs GRN", 1);
            //ReportAssign("SchVsGrn", "ViwSupscheduleAmdRtpNew", "Reports\\SchVsGrnRptNew.rpt", "ItemCode", "Item Code", "Reports\\SchVsGrnRptNew.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Inspection", 1);
            //ReportAssign("FinalInspection", "Tbl_FinalInspHd", "Reports\\FinalInsp.rpt", "InspNo", "Inspection No", "Reports\\FinalInsp.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Inspection", 1);
            ReportAssign("SchVsGrn", "ViwSupscheduleAmdRtpNew", "Reports\\SchVsGrnRptNew.rpt", "ItemCode", "ItemCode Code", "Reports\\SchVsGrnRptNew.rpt", "ScheduleDate", "Schedule Date", 0, "ScheduleDate", 0, 1, 0, "SupplierCode", "Supplier Code", "", "", 0, "Supplier Schedule Vs Grn", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbnCustomerRejPPM_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustRejPPM", "ViwCustRejPpm", "Reports\\CustRejPPM.rpt", "CustomerCode", "Customer Code", "Reports\\CustRejPPM.rpt", "InvoiceDate", "Invoice Date", 0, "InvoiceDate", 0, 1, 0, "PartCode", "Part Code", "", "", 0, "Customer Rejection PPM", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnLeakTest1_Click(object sender, EventArgs e)
        {
            
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("LeakTest1", "Tbl_logindetails", "Reports\\LeakTest.rpt", "","", "Reports\\LeakTest.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Leak Test 1", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("LeakTest1", "Tbl_logindetails", "Reports\\LeakTest.rpt", "UserName", "User Name", "Reports\\LeakTest.rpt", "", " ", 0, "EntryDate", 0, 0, 0, "", " ", "", "", 0, "Leak Test 1", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnLeakTest2_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("LeakTest2", "Tbl_logindetails", "Reports\\LeakTest1.rpt", "", "", "Reports\\LeakTest1.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Leak Test 2", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("LeakTest2", "Tbl_logindetails", "Reports\\LeakTest1.rpt", "UserName", "User Name", "Reports\\LeakTest1.rpt", "", " ", 0, "EntryDate", 0, 0, 0, "", " ", "", "", 0, "Leak Test 2", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnLeakageTesk_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("LeakageTest", "Tbl_logindetails", "Reports\\InsRptAQSP.rpt", "", "", "Reports\\InsRptAQSP.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Leakage Test Rpt", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("LeakageTest", "Tbl_logindetails", "Reports\\InsRptAQSP.rpt", "UserName", "User Name", "Reports\\InsRptAQSP.rpt", "", " ", 0, "EntryDate", 0, 0, 0, "", " ", "", "", 0, "Leakage Test", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnDyePenetRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("DyePenetrantExam", "Tbl_logindetails", "Reports\\DyePene.rpt", "", "", "Reports\\DyePene.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnMB_Click(object sender, EventArgs e)
        {

        }

        private void RbtnFinalDim_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MB FinalReport", "Tbl_FinalInspHd", "Reports\\MBFinalReport.rpt", "InspNo", "Inspection No", "Reports\\MBFinalReport.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Dimension", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnSCDim_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MB SCReport", "Tbl_SCInspHD", "Reports\\MBFinalSCReport.rpt", "InspNo", "Inspection No", "Reports\\MBFinalSCReport.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "ProdCode", "Item Code", "", "", 0, "SC Dimension", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnWieldSeam_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("WeldSeam", "Tbl_SCInspHD", "Reports\\WeldSeam.rpt", "", "", "Reports\\WeldSeam.rpt", "", " ", 0, "", 0, 0, 0, "", "", "", "", 0, "Wield Seam Ray Testing Report", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("WeldSeam", "Tbl_SCInspHD", "Reports\\WeldSeam.rpt", "InspNo", "Inspection No", "Reports\\WeldSeam.rpt", "", " ", 0, "InspDt", 0, 0, 0, "", "", "", "", 0, "Wield Seam Ray Testing", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void Rbtn_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("DyePenetrant", "Tbl_SCInspHD", "Reports\\ASTM-SS321.rpt", "", "", "Reports\\ASTM-SS321.rpt", "", " ", 0, "", 0, 0, 0, "", "", "", "", 0, "Dye Penetrant Detection Report", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("DyePenetrant", "Tbl_SCInspHD", "Reports\\ASTM-SS321.rpt", "InspNo", "Inspection No", "Reports\\ASTM-SS321.rpt", "", " ", 0, "InspDt", 0, 0, 0, "", "", "", "", 0, "Dye Penetrant Detection", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnMAR_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Bellows Material Analysis", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RptnMARFlange_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Flange Material Analysis Report", "ViwFlangeGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Flange Material Analysis", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnVendorRating_Click(object sender, EventArgs e)
        {
            FrmVendorRating VendorRating = new FrmVendorRating();
            VendorRating.WindowState = FormWindowState.Maximized;
            VendorRating.Show();
            VendorRating.BringToFront();
        }

        private void RbtnInhousePPM_Click(object sender, EventArgs e)
        {
            FrmInhousePpmRpt InhousePpmRpt = new FrmInhousePpmRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InhousePpmRpt.TopLevel = false;
            InhousePpmRpt.Parent = this.splitContainer1.Panel2;
            InhousePpmRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InhousePpmRpt);
            InhousePpmRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InhousePpmRpt.Width)) / 2), 0);
            InhousePpmRpt.WindowState = FormWindowState.Normal;
            InhousePpmRpt.Show();
            InhousePpmRpt.BringToFront();
        }

        private void Rbtn_QualityRatingRams_Click(object sender, EventArgs e)
        {
            FrmQualityratingforVendorRams QualityratingforVendorRams = new FrmQualityratingforVendorRams();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            QualityratingforVendorRams.TopLevel = false;
            QualityratingforVendorRams.Parent = this.splitContainer1.Panel2;
            QualityratingforVendorRams.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QualityratingforVendorRams);
            QualityratingforVendorRams.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QualityratingforVendorRams.Width)) / 2), 0);
            QualityratingforVendorRams.WindowState = FormWindowState.Normal;
            QualityratingforVendorRams.Show();
            QualityratingforVendorRams.BringToFront();
        }
    }
}
