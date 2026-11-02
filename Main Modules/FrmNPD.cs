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
    public partial class FrmNPD : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();

        //Master

        //FrmNPDActivity NPDActivity = new FrmNPDActivity();
        //FrmNPDDepartment NPDDepartment = new FrmNPDDepartment();
        //FrmNPDDesignation NPDDesignation = new FrmNPDDesignation();
        //FrmNPDDivision NPDDivision = new FrmNPDDivision();
        FrmRepNew RepNew = new FrmRepNew();
        FrmReport Report = new FrmReport();
        //FrmFMEAPotential FMEAProcess = new FrmFMEAPotential();
       // FrmNPDEmployee NPDEmployee = new FrmNPDEmployee();

        //Transactions

        FrmAPQP APQP = new FrmAPQP();
        FrmCFT CFT = new FrmCFT();

        public FrmNPD()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
          
            //NPDEmployee.Hide();
            APQP.Hide();
            CFT.Hide();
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
                for (int i = 0; i <= RbnNPD.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnNPD.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
                        {
                            try
                            {

                                string name1 = RbnNPD.Tabs[i].Name;
                                string name = RbnNPD.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnNPD.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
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


        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnNPD.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnNPD.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnNPD.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        //RbnNPD.Tabs[i].Groups[0].Items[j].Visible = false;

                        if (RbnNPD.Tabs[i].Groups[0].Items[j].Name == "RbtnRFQMain")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnRFQMain, Dt);
                        }
                        //if (RbnNPD.Tabs[i].Groups[0].Items[j].Name == "RbtnPacking")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnPacking);
                        //}
                    }
                    else if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnNPD.Tabs[i].Groups[0].Items[j].Visible = false;
                    }

                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "NPD", "");
            for (int i = 0; i <= RbnNPD.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnNPD.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnNPD.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnNPD.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        //if (RbnNPD.Tabs[i].Groups[0].Items[j].Name == "RbtnPacking")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnPacking, Dt);
                        //}

                        if (RbnNPD.Tabs[i].Groups[0].Items[j].Name == "RbtnRFQMain")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnRFQMain, Dt);
                        }
                    }
                    else if (RbnNPD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnNPD.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnNPD.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }

                }
            }
        }

        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
          int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet, string AccYear)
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
            MdlAuto.StrRptAccYear = AccYear;

        }

        private void FrmNPDMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "NPD -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnNPD.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void FrmNPDMDInew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //con = SW.SwotConnection();
                    //con.Open();
                    //cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    //timer1.Stop();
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

        private void RbnNPDDivision_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmNPDDivision NPDDivisionMaster = new FrmNPDDivision();
            //splitContainer1.Panel2.Controls.Clear();
            //NPDDivisionMaster.TopLevel = false;
            //NPDDivisionMaster.Parent = this.splitContainer1.Panel2;
            //NPDDivisionMaster.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(NPDDivisionMaster);
            //NPDDivisionMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDDivisionMaster.Width)) / 2), 0);
            //NPDDivisionMaster.WindowState = FormWindowState.Normal;
            //NPDDivisionMaster.StartPosition = FormStartPosition.CenterParent;
            //NPDDivisionMaster.Show();
            //NPDDivisionMaster.BringToFront();
        }

        private void RbnNPDDepartment_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmNPDDepartment NPDDepartment = new FrmNPDDepartment(); ;
            //splitContainer1.Panel2.Controls.Clear();
            //NPDDepartment.TopLevel = false;
            //NPDDepartment.Parent = this.splitContainer1.Panel2;
            //NPDDepartment.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(NPDDepartment);
            //NPDDepartment.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDDepartment.Width)) / 2), 0);
            //NPDDepartment.WindowState = FormWindowState.Normal;


            //NPDDepartment.StartPosition = FormStartPosition.CenterParent;
            //NPDDepartment.Show();
            //NPDDepartment.BringToFront();
        }

        private void RbnNPDDesignation_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmNPDDesignation NPDDesignation = new FrmNPDDesignation();
            //splitContainer1.Panel2.Controls.Clear();
            //NPDDesignation.TopLevel = false;
            //NPDDesignation.Parent = this.splitContainer1.Panel2;
            //NPDDesignation.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(NPDDesignation);
            //NPDDesignation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDDesignation.Width)) / 2), 0);
            //NPDDesignation.WindowState = FormWindowState.Normal;
            //NPDDesignation.StartPosition = FormStartPosition.CenterParent;
            //NPDDesignation.Show();
            //NPDDesignation.BringToFront();
        }

        private void RbnNPDActivity_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmNPDActivity NPDActivity = new FrmNPDActivity();
            //splitContainer1.Panel2.Controls.Clear();
            //NPDActivity.TopLevel = false;
            //NPDActivity.Parent = this.splitContainer1.Panel2;
            //NPDActivity.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(NPDActivity);
            //NPDActivity.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDActivity.Width)) / 2), 0);
            //NPDActivity.WindowState = FormWindowState.Normal;
            //NPDActivity.StartPosition = FormStartPosition.CenterParent;
            //NPDActivity.Show();
            //NPDActivity.BringToFront();
        }

        private void RbnNPDEmployee_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmNPDEmployee NPDEmployee = new FrmNPDEmployee();
            //splitContainer1.Panel2.Controls.Clear();
            //NPDEmployee.TopLevel = false;
            //NPDEmployee.Parent = this.splitContainer1.Panel2;
            //NPDEmployee.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(NPDEmployee);
            //NPDEmployee.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDEmployee.Width)) / 2), 0);
            //NPDEmployee.WindowState = FormWindowState.Normal;
            //NPDEmployee.StartPosition = FormStartPosition.CenterParent;
            //NPDEmployee.Show();
            //NPDEmployee.BringToFront();
        }

        private void RbnRiskAnalysis_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmRiskAnalysis RiskAnalysis = new FrmRiskAnalysis();
            splitContainer1.Panel2.Controls.Clear();
            RiskAnalysis.TopLevel = false;
            RiskAnalysis.Parent = this.splitContainer1.Panel2;
            RiskAnalysis.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RiskAnalysis);
            RiskAnalysis.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RiskAnalysis.Width)) / 2), 0);
            RiskAnalysis.WindowState = FormWindowState.Normal;
            RiskAnalysis.StartPosition = FormStartPosition.CenterParent;
            RiskAnalysis.Show();
            RiskAnalysis.BringToFront();
        }

        private void RbnProcessInputFrm_Click(object sender, EventArgs e)
        {

            ControlsMin();
            FrmProcessInput ProcessInput = new FrmProcessInput();
            splitContainer1.Panel2.Controls.Clear();
            ProcessInput.TopLevel = false;
            ProcessInput.Parent = this.splitContainer1.Panel2;
            ProcessInput.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessInput);
            ProcessInput.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessInput.Width)) / 2), 0);
            ProcessInput.WindowState = FormWindowState.Normal;
            ProcessInput.StartPosition = FormStartPosition.CenterParent;
            ProcessInput.Show();
            ProcessInput.BringToFront();
        }

        private void RbnAPQP_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmAPQP APQP = new FrmAPQP();
            //splitContainer1.Panel2.Controls.Clear();
            //APQP.TopLevel = false;
            //APQP.Parent = this.splitContainer1.Panel2;
            //APQP.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(APQP);
            //APQP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(APQP.Width)) / 2), 0);
            //APQP.WindowState = FormWindowState.Normal;
            //APQP.StartPosition = FormStartPosition.CenterParent;
            //APQP.Show();
            //APQP.BringToFront();
        }

        private void RbnCFT_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCFT CFT = new FrmCFT();
            splitContainer1.Panel2.Controls.Clear();
            CFT.TopLevel = false;
            CFT.Parent = this.splitContainer1.Panel2;
            CFT.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CFT);
            CFT.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CFT.Width)) / 2), 0);
            CFT.WindowState = FormWindowState.Normal;
            CFT.StartPosition = FormStartPosition.CenterParent;
            CFT.Show();
            CFT.BringToFront();
        }

       
        private void RbtnAPQPRep_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("APQP", "Tbl_NPDAPQPHd", "Reports\\APQP.rpt", "APQPNo", "APQP No", "Reports\\APQP.rpt", "APQPDate", "APQP Date", 0, "", 0, 0, 0, "", "", "", "", 0, "APQP TIMING PLAN", 1, "Accyear");
            //Report.MdiParent = this;
            //Report.TopLevel = false;
            //Report.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Report);
            //Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            //Report.WindowState = FormWindowState.Normal;
            //Report.Show();
            //Report.BringToFront();
            //Report.FormActivated();

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("APQP", "Tbl_NPDAPQPHd", "Reports\\APQP.rpt", "APQPNo", "APQP No", "Reports\\APQP.rpt", "APQPDate", "", 0, "APQPDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "APQP TIMING PLAN", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnAPQPMeasurable_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("APQPMeasurable", "Tbl_APQPMeasurableHd", "Reports\\APQPMeasurable.rpt", "EntryNo", "Entry No", "Reports\\APQPMeasurable.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "APQP MEASURABLE", 1, "Accyear");
            //Report.MdiParent = this;
            //Report.TopLevel = false;
            //Report.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Report);
            //Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            //Report.WindowState = FormWindowState.Normal;
            //Report.Show();
            //Report.BringToFront();
            //Report.FormActivated();
        }

        private void RbtnCFTRep_Click(object sender, EventArgs e)
        {
         
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CFT", "Tbl_NPDCFTHd", "Reports\\CFT.rpt", "CFTNo", "CFT No", "Reports\\CFT.rpt", "CFTDate", "", 0, "CFTDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "LIST OF MDT MEMBERS", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnRiskAnalysis_Click(object sender, EventArgs e)
        {
   

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RiskAnalysis", "Tbl_NPDRiskHd", "Reports\\RiskAnalysis.rpt", "EntryNo", "Entry No", "Reports\\RiskAnalysis.rpt", "EntryDt", "", 0, "EntryDt", 0, 0, 0, "PartNo", "Part No", "", "", 0, "RISK ANALYSIS", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnNET_Click(object sender, EventArgs e)
        {
           
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("NETG", "Tbl_NETGHD", "Reports\\NETG.rpt", "EntryNo", "Entry No", "Reports\\NETG.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "NEW EQUIPMENT, TOOLING, FACILITIES,INSTRUMENTS,GUAGES AND TEST EQUIPMENT PLAN", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnFRReport_Click(object sender, EventArgs e)
        {
         
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("FR", "Tbl_Feasibility", "Reports\\FR.rpt", "EntryNo", "Entry No", "Reports\\FR.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "MANUFACTURING FEASIBILITY REVEIW REPORT", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnTFC_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("TFC", "Tbl_TeamFeasbilityHd", "Reports\\TFC.rpt", "EntryNo", "Entry No", "Reports\\TFC.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "TEAM FEASIBILITY COMMITMENT", 1, "Accyear");
            //Report.MdiParent = this;
            //Report.TopLevel = false;
            //Report.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Report);
            //Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            //Report.WindowState = FormWindowState.Normal;
            //Report.Show();
            //Report.BringToFront();
            //Report.FormActivated();
        }

        private void RbtnSC_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SC", "Tbl_SpecialCharHd", "Reports\\SC.rpt", "EntryNo", "Entry No", "Reports\\SC.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "IDENTIFICATION OF PRODUCT / PROCESS SPECIAL CHARACTERISTICS", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnPS_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PS", "Tbl_PackingStandHd", "Reports\\PS.rpt", "EntryNo", "Entry No", "Reports\\PS.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PACKING STANDARD", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnPFD_Click(object sender, EventArgs e)
        {
    
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PFD", "Tbl_ProcessFlowChartHd", "Reports\\PFD.rpt", "EntryNo", "Entry No", "Reports\\PFD.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PROCESS FLOW DIAGRAM", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnProcess_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports\\ProcessInput.rpt", "EntryNo", "Entry No", "Reports\\ProcessInput.rpt", "EntryDt", "", 0, "EntryDt", 0, 0, 0, "", "", "", "", 0, "Process Input", 1);
            ////ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
        }

        private void RbtnPFMEA_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PFMEA", "Tbl_ProcessFMEAHd", "Reports\\PFMEA.rpt", "EntryNo", "Entry No", "Reports\\PFMEA.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "POTENTIAL FAILURE MODE AND EFFECT ANALYSIS", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnChar_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Charteristics", "Tbl_CharMatrixHd", "Reports\\CharacteristicMatrix.rpt", "EntryNo", "Entry No", "Reports\\CharacteristicMatrix.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "CHARACTERISTICS MATRIX", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnSPCP_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SPCP", "Tbl_ProcessControlHd", "Reports\\SPCP.rpt", "EntryNo", "Entry No", "Reports\\SPCP.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "STATISTICAL PROCESS CONTROL PLAN", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnMSAP_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MSAP", "Tbl_AnalysisPlanHd", "Reports\\MSAP.rpt", "EntryNo", "Entry No", "Reports\\MSAP.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "MEASUREMENT SYSTEM ANALYSIS PLAN", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnPV_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PV", "Tbl_NPDPVHd", "Reports\\PV.rpt", "PVRNo", "PVR No", "Reports\\PV.rpt", "PVRDate", "", 0, "PVRDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PROCESS VALIDATION RECORD", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnPLCPRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Pre-LAUNCHCONTROLPLAN", "Tbl_NPDPCPLHd", "Reports\\PreLaunchControlPlan.rpt", "PCPLNo", "PCPL No", "Reports\\PreLaunchControlPlan.rpt", "PCPLDate", "", 0, "PCPLDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Pre-LAUNCH CONTROL PLAN", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnTGRRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("TGR", "Tbl_ThingsHd", "Reports\\TGR.rpt", "EntryNo", "Entry No", "Reports\\TGR.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "THINGS GONE RIGHT / THINGS GONE WRONG DURING DEVELOPMENT", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnPERep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PE", "Tbl_PackingSolutionHd", "Reports\\PE.rpt", "EntryNo", "Entry No", "Reports\\PE.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PACKING EVALUATION REPORT", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnMSARep_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("MSA", "Tbl_MSAHd", "Reports\\MSA.rpt", "MSANo", "MSA No", "Reports\\MSA.rpt", "MSADate", "", 0, "MSADate", 0, 0, 0, "", "", "", "", 0, "MEASUREMENT SYSTEM ANALYSIS", 1);
            ////ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
        }

        private void RbtnORRep_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("OR", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "", "", "", "", 0, "ORDER REVIEW CHECKLIST", 1);
            ////ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
        }

        private void RbtnPPAPRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PPAP", "Tbl_PPAPHd", "Reports\\PPAP.rpt", "EntryNo", "Entry No", "Reports\\PPAP.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PRODUCTION PART APPROVAL PROCESS", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnFeasibilityRev_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("FeasibilityRev", "Tbl_Feasibility", "Reports\\Feasibility Review.rpt", "EntryNo", "Entry No", "Reports\\Feasibility Review.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Manufacturing Feasibility Review Report", 1);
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

        private void RbtnPPAPCheckListRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PPAPCheckList", "Tbl_PPAPCheckListHd", "Reports\\PPAPCheckList.rpt", "EntryNo", "Entry No", "Reports\\PPAPCheckList.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PPAP CHECK LIST", 1);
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

        private void RbtnBOMRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("BOM", "Tbl_BOMDHD", "Reports\\Bom.rpt", "EntryNo", "Entry No", "Reports\\Bom.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "BILL OF MATERIAL , RESPONSIBILITY - DEVELOPMENT", 1);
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

        private void RbtnDocumentationRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Documentation", "Tbl_DocumentationHd", "Reports\\Documentation.rpt", "EntryNo", "Entry No", "Reports\\Documentation.rpt", "EntryDt", "", 0, "EntryDt", 0, 0, 0, "PartNo", "Part No", "", "", 0, "DOCUMENTATION / ACTIVITY REQUIREMENT,RESPONSIBILITY - ALL APPLICABLE DEPT.", 1);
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

        private void RbtnMouldingSpecRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Moulding", "Tbl_MouldingHostHd", "Reports\\MouldingSpec.rpt", "EntryNo", "Entry No", "Reports\\MouldingSpec.rpt", "EntryDt", "", 0, "EntryDt", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Moulding & Hose Specific Documents", 1);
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

        private void RbtnProductQualityRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ProductQuality", "Tbl_ProductQualityHt", "Reports\\ProductQuality.rpt", "EntryNo", "Entry No", "Reports\\ProductQuality.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PRODUCT QUALITY PLANNING SUMMARY AND SIGN - OFF", 1);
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

        private void RbtnQualityControlDept_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("QualityControl", "Tbl_QualityControlHd", "Reports\\QualityControlDept.rpt", "EntryNo", "Entry No", "Reports\\QualityControlDept.rpt", "EntryDt", "", 0, "EntryDt", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Quality Control Department", 1);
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

        private void RbtnCheckingAidsListRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CheckingAdisList", "Tbl_CheckingAidsHd", "Reports\\CheckingAdisList1.rpt", "EntryNo", "Entry No", "Reports\\CheckingAdisList1.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Checking Adis List", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnIndustrialRubberPdtRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("IndustrialRubber", "Tbl_IndustrialHd", "Reports\\IndustrialRubberProduct.rpt", "EntryNo", "Entry No", "Reports\\IndustrialRubberProduct.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartCode", "Part Code", "", "", 0, "Industrial Rubber Products", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnTimingPlanRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("TimingPlan", "Tbl_TimingPlanHd", "Reports\\TimingPlan.rpt", "EntryNo", "Entry No", "Reports\\TimingPlan.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "TIMING PLAN FOR NEW EQUIPMENT , TOOLING , GAUGES AND TEST EQUIPMENT DEVELOPMENT", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnMSABiasRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MSABias", "Tbl_MSABiasHd", "Reports\\MSABias.rpt", "EntryNo", "Entry No", "Reports\\MSABias.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Measurement System Analysis - Bias Worksheet", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "eports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnPartSubRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PartWarrant", "Tbl_PartSubWarrant", "Reports\\PartSubWarrant.rpt", "EntryNo", "Entry No", "Reports\\PartSubWarrant.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Part Submission Warrant", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "eports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnQualityManualRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("QualityManual", "Tbl_ManualHd", "Reports\\QualityManual.rpt", "EntryNo", "Entry No", "Reports\\QualityManual.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartCode", "Part Code", "", "", 0, "LABORATORY QUALITY MANUAL", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "eports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbtnQPSRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("QPS", "Tbl_NPDQualityHd", "Reports\\QUALITYPLANNINGSIGN-OFF.rpt", "QPSNo", "QPS No", "Reports\\QUALITYPLANNINGSIGN-OFF.rpt", "QPSDate", "", 0, "QPSDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "QUALITY PLANNING SIGN - OFF", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "eports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

        private void RbnNPD_RibbonEvent(object sender, C1.Win.C1Ribbon.RibbonEventArgs e)
        {

        }

        private void RbtnOperationStandRep_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("OperationStandard", "Tbl_NPDOperationHd", "Reports\\OperationStandard.rpt", "EntryNo", "Entry No", "Reports\\OperationStandard.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "", "", "", "", 0, "OPERATION STANDARD", 1);
            ////ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "eports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
        }

        private void RbtnOrderReviewRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OR", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "Reports\\OrderReviewCheck List.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "ORDER REVIEW CHECKLIST", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnProcessInputRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports\\ProcessInput.rpt", "EntryNo", "Entry No", "Reports\\ProcessInput.rpt", "EntryDt", "", 0, "EntryDt", 0, 0, 0, "PartNo", "Part No", "", "", 0, "Process Input", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnTeamFeasibilityRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("TFC", "Tbl_TeamFeasbilityHd", "Reports\\TFC.rpt", "EntryNo", "Entry No", "Reports\\TFC.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "TEAM FEASIBILITY COMMITMENT", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnMeasurementSystem_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MSA", "Tbl_MSAHd", "Reports\\MSA.rpt", "MSANo", "MSA No", "Reports\\MSA.rpt", "MSADate", "", 0, "MSADate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "MEASUREMENT SYSTEM ANALYSIS", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnOperationStandardRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OperationStandard", "Tbl_NPDOperationHd", "Reports\\OperationStandard.rpt", "EntryNo", "Entry No", "Reports\\OperationStandard.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "OPERATION STANDARD", 1);
            //ReportAssign("OrderReviewCheckList", "Tbl_OrderReview", "Reports\\OrderReviewCheck List.rpt", "EntryNo", "Entry No", "eports\\OrderReviewCheck List.rpt", "EntryDate", "Entry Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Order Review Check List", 1, "");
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

 

        private void RbtnPartMaster_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDModulePartMaster NPDPartMaster = new FrmNPDModulePartMaster();
            splitContainer1.Panel2.Controls.Clear();
            NPDPartMaster.TopLevel = false;
            NPDPartMaster.Parent = this.splitContainer1.Panel2;
            NPDPartMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NPDPartMaster);
            NPDPartMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDPartMaster.Width)) / 2), 0);
            NPDPartMaster.WindowState = FormWindowState.Normal;
            NPDPartMaster.StartPosition = FormStartPosition.CenterParent;
            NPDPartMaster.Show();
            NPDPartMaster.BringToFront();
        }

        private void RbtnFeasibilityReview_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDFeasibility FeasibilityReviewRep = new FrmNPDFeasibility();
            splitContainer1.Panel2.Controls.Clear();
            FeasibilityReviewRep.TopLevel = false;
            FeasibilityReviewRep.Parent = this.splitContainer1.Panel2;
            FeasibilityReviewRep.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FeasibilityReviewRep);
            FeasibilityReviewRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FeasibilityReviewRep.Width)) / 2), 0);
            FeasibilityReviewRep.WindowState = FormWindowState.Normal;
            FeasibilityReviewRep.StartPosition = FormStartPosition.CenterParent;
            FeasibilityReviewRep.Show();
            FeasibilityReviewRep.BringToFront();
        }

        private void RbtnProcessInput_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDProcessInput NPDProcessInput = new FrmNPDProcessInput();
            splitContainer1.Panel2.Controls.Clear();
            NPDProcessInput.TopLevel = false;
            NPDProcessInput.Parent = this.splitContainer1.Panel2;
            NPDProcessInput.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NPDProcessInput);
            NPDProcessInput.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDProcessInput.Width)) / 2), 0);
            NPDProcessInput.WindowState = FormWindowState.Normal;
            NPDProcessInput.StartPosition = FormStartPosition.CenterParent;
            NPDProcessInput.Show();
            NPDProcessInput.BringToFront();
        }

        private void RbtnRiskAnalysis_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDRiskAnalysis NPDRiskAnalysis = new FrmNPDRiskAnalysis();
            splitContainer1.Panel2.Controls.Clear();
            NPDRiskAnalysis.TopLevel = false;
            NPDRiskAnalysis.Parent = this.splitContainer1.Panel2;
            NPDRiskAnalysis.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NPDRiskAnalysis);
            NPDRiskAnalysis.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDRiskAnalysis.Width)) / 2), 0);
            NPDRiskAnalysis.WindowState = FormWindowState.Normal;
            NPDRiskAnalysis.StartPosition = FormStartPosition.CenterParent;
            NPDRiskAnalysis.Show();
            NPDRiskAnalysis.BringToFront();
        }

        private void RbtnBOM_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmBillOfMaterial BillOfMaterial = new FrmBillOfMaterial();
            splitContainer1.Panel2.Controls.Clear();
            BillOfMaterial.TopLevel = false;
            BillOfMaterial.Parent = this.splitContainer1.Panel2;
            BillOfMaterial.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BillOfMaterial);
            BillOfMaterial.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BillOfMaterial.Width)) / 2), 0);
            BillOfMaterial.WindowState = FormWindowState.Normal;
            BillOfMaterial.StartPosition = FormStartPosition.CenterParent;
            BillOfMaterial.Show();
            BillOfMaterial.BringToFront();
        }

        private void RbtnIdentificationofspecialproduct_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmProcessSpecialChar ProcessSpecialChar = new FrmProcessSpecialChar();
            splitContainer1.Panel2.Controls.Clear();
            ProcessSpecialChar.TopLevel = false;
            ProcessSpecialChar.Parent = this.splitContainer1.Panel2;
            ProcessSpecialChar.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessSpecialChar);
            ProcessSpecialChar.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessSpecialChar.Width)) / 2), 0);
            ProcessSpecialChar.WindowState = FormWindowState.Normal;
            ProcessSpecialChar.StartPosition = FormStartPosition.CenterParent;
            ProcessSpecialChar.Show();
            ProcessSpecialChar.BringToFront();
        }

        private void RbtnCFT_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCFT CFT = new FrmCFT();
            splitContainer1.Panel2.Controls.Clear();
            CFT.TopLevel = false;
            CFT.Parent = this.splitContainer1.Panel2;
            CFT.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CFT);
            CFT.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CFT.Width)) / 2), 0);
            CFT.WindowState = FormWindowState.Normal;
            CFT.StartPosition = FormStartPosition.CenterParent;
            CFT.Show();
            CFT.BringToFront();
        }

        private void RbtnProcessInputScreen_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDProcessInput ProcessInput = new FrmNPDProcessInput();
            splitContainer1.Panel2.Controls.Clear();
            ProcessInput.TopLevel = false;
            ProcessInput.Parent = this.splitContainer1.Panel2;
            ProcessInput.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessInput);
            ProcessInput.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessInput.Width)) / 2), 0);
            ProcessInput.WindowState = FormWindowState.Normal;
            ProcessInput.StartPosition = FormStartPosition.CenterParent;
            ProcessInput.Show();
            ProcessInput.BringToFront();
        }

        private void RbtnFailureMode_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmFMEA FMEA = new FrmFMEA();
            splitContainer1.Panel2.Controls.Clear();
            FMEA.TopLevel = false;
            FMEA.Parent = this.splitContainer1.Panel2;
            FMEA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FMEA);
            FMEA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FMEA.Width)) / 2), 0);
            FMEA.WindowState = FormWindowState.Normal;
            FMEA.StartPosition = FormStartPosition.CenterParent;
            FMEA.Show();
            FMEA.BringToFront();
        }

        private void RbtnNETG_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNETG NETG = new FrmNETG();
            splitContainer1.Panel2.Controls.Clear();
            NETG.TopLevel = false;
            NETG.Parent = this.splitContainer1.Panel2;
            NETG.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NETG);
            NETG.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NETG.Width)) / 2), 0);
            NETG.WindowState = FormWindowState.Normal;
            NETG.StartPosition = FormStartPosition.CenterParent;
            NETG.Show();
            NETG.BringToFront();
        }

        private void RbtnPFD_Click_1(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PFD", "Tbl_NPDProcessFlowChartHd", "Reports\\PFD.rpt", "EntryNo", "Entry No", "Reports\\PFD.rpt", "EntryDate", "", 0, "EntryDate", 0, 0, 0, "PartNo", "Part No", "", "", 0, "PROCESS FLOW DIAGRAM", 1);
            //ReportAssign("ProcessInput", "Tbl_ProcessInputHd", "Reports//ProcessInput.rpt", "EntryNo", "Entry No", "Reports//ProcessInput.rpt", "", "", 0, "EntryDt", 0, 1, 0,"", "Entry Date", "", "", 0, "Process Input", 1);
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

        private void RbtnPackingStandard_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPackingStandard PackingStandard = new FrmPackingStandard();
            splitContainer1.Panel2.Controls.Clear();
            PackingStandard.TopLevel = false;
            PackingStandard.Parent = this.splitContainer1.Panel2;
            PackingStandard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PackingStandard);
            PackingStandard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PackingStandard.Width)) / 2), 0);
            PackingStandard.WindowState = FormWindowState.Normal;
            PackingStandard.StartPosition = FormStartPosition.CenterParent;
            PackingStandard.Show();
            PackingStandard.BringToFront();
        }

        private void RbtnProcessFlowChart_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmProcessNPDFlowChart ProcessNPDFlowChart = new FrmProcessNPDFlowChart();
            splitContainer1.Panel2.Controls.Clear();
            ProcessNPDFlowChart.TopLevel = false;
            ProcessNPDFlowChart.Parent = this.splitContainer1.Panel2;
            ProcessNPDFlowChart.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessNPDFlowChart);
            ProcessNPDFlowChart.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessNPDFlowChart.Width)) / 2), 0);
            ProcessNPDFlowChart.WindowState = FormWindowState.Normal;
            ProcessNPDFlowChart.StartPosition = FormStartPosition.CenterParent;
            ProcessNPDFlowChart.Show();
            ProcessNPDFlowChart.BringToFront();
        }

        private void RbtnCharacteristicMatrix_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCharacteristicMatrix CharacteristicMatrix = new FrmCharacteristicMatrix();
            splitContainer1.Panel2.Controls.Clear();
            CharacteristicMatrix.TopLevel = false;
            CharacteristicMatrix.Parent = this.splitContainer1.Panel2;
            CharacteristicMatrix.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CharacteristicMatrix);
            CharacteristicMatrix.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CharacteristicMatrix.Width)) / 2), 0);
            CharacteristicMatrix.WindowState = FormWindowState.Normal;
            CharacteristicMatrix.StartPosition = FormStartPosition.CenterParent;
            CharacteristicMatrix.Show();
            CharacteristicMatrix.BringToFront();

        }

        private void PFMEA_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmFMEA FMEA = new FrmFMEA();
            splitContainer1.Panel2.Controls.Clear();
            FMEA.TopLevel = false;
            FMEA.Parent = this.splitContainer1.Panel2;
            FMEA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FMEA);
            FMEA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FMEA.Width)) / 2), 0);
            FMEA.WindowState = FormWindowState.Normal;
            FMEA.StartPosition = FormStartPosition.CenterParent;
            FMEA.Show();
            FMEA.BringToFront();

        }

        private void RbtnPLCP_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPLCP PLCP = new FrmPLCP();
            splitContainer1.Panel2.Controls.Clear();
            PLCP.TopLevel = false;
            PLCP.Parent = this.splitContainer1.Panel2;
            PLCP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PLCP);
            PLCP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PLCP.Width)) / 2), 0);
            PLCP.WindowState = FormWindowState.Normal;
            PLCP.StartPosition = FormStartPosition.CenterParent;
            PLCP.Show();
            PLCP.BringToFront();

        }

        private void RbtnFloorPlan_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmFloorPlanReview FloorPlanReview = new FrmFloorPlanReview();
            //splitContainer1.Panel2.Controls.Clear();
            //FloorPlanReview.TopLevel = false;
            //FloorPlanReview.Parent = this.splitContainer1.Panel2;
            //FloorPlanReview.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(FloorPlanReview);
            //FloorPlanReview.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FloorPlanReview.Width)) / 2), 0);
            //FloorPlanReview.WindowState = FormWindowState.Normal;
            //FloorPlanReview.StartPosition = FormStartPosition.CenterParent;
            //FloorPlanReview.Show();
            //FloorPlanReview.BringToFront();
        }

        private void RbtnMSA_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMeasurementSysPlan MeasurementSysPlan = new FrmMeasurementSysPlan();
            splitContainer1.Panel2.Controls.Clear();
            MeasurementSysPlan.TopLevel = false;
            MeasurementSysPlan.Parent = this.splitContainer1.Panel2;
            MeasurementSysPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MeasurementSysPlan);
            MeasurementSysPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MeasurementSysPlan.Width)) / 2), 0);
            MeasurementSysPlan.WindowState = FormWindowState.Normal;
            MeasurementSysPlan.StartPosition = FormStartPosition.CenterParent;
            MeasurementSysPlan.Show();
            MeasurementSysPlan.BringToFront();
        }

        private void RbtnMSAScreen_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMSA MSA = new FrmMSA();
            splitContainer1.Panel2.Controls.Clear();
            MSA.TopLevel = false;
            MSA.Parent = this.splitContainer1.Panel2;
            MSA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MSA);
            MSA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MSA.Width)) / 2), 0);
            MSA.WindowState = FormWindowState.Normal;
            MSA.StartPosition = FormStartPosition.CenterParent;
            MSA.Show();
            MSA.BringToFront();
        }

        private void RbtnPV_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPV PV = new FrmPV();
            splitContainer1.Panel2.Controls.Clear();
            PV.TopLevel = false;
            PV.Parent = this.splitContainer1.Panel2;
            PV.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PV);
            PV.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PV.Width)) / 2), 0);
            PV.WindowState = FormWindowState.Normal;
            PV.StartPosition = FormStartPosition.CenterParent;
            PV.Show();
            PV.BringToFront();
        }

        private void RbtnPackingEvaluation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPackingEvaluation PackingEvaluation = new FrmPackingEvaluation();
            splitContainer1.Panel2.Controls.Clear();
            PackingEvaluation.TopLevel = false;
            PackingEvaluation.Parent = this.splitContainer1.Panel2;
            PackingEvaluation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PackingEvaluation);
            PackingEvaluation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PackingEvaluation.Width)) / 2), 0);
            PackingEvaluation.WindowState = FormWindowState.Normal;
            PackingEvaluation.StartPosition = FormStartPosition.CenterParent;
            PackingEvaluation.Show();
            PackingEvaluation.BringToFront();
        }

        private void RbtnPrelaunch_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPLCP PLCP = new FrmPLCP();
            splitContainer1.Panel2.Controls.Clear();
            PLCP.TopLevel = false;
            PLCP.Parent = this.splitContainer1.Panel2;
            PLCP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PLCP);
            PLCP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PLCP.Width)) / 2), 0);
            PLCP.WindowState = FormWindowState.Normal;
            PLCP.StartPosition = FormStartPosition.CenterParent;
            PLCP.Show();
            PLCP.BringToFront();
        }

        private void RbtnSpecialProduct_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmProcessSpecialChar ProcessSpecialChar = new FrmProcessSpecialChar();
            splitContainer1.Panel2.Controls.Clear();
            ProcessSpecialChar.TopLevel = false;
            ProcessSpecialChar.Parent = this.splitContainer1.Panel2;
            ProcessSpecialChar.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessSpecialChar);
            ProcessSpecialChar.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessSpecialChar.Width)) / 2), 0);
            ProcessSpecialChar.WindowState = FormWindowState.Normal;
            ProcessSpecialChar.StartPosition = FormStartPosition.CenterParent;
            ProcessSpecialChar.Show();
            ProcessSpecialChar.BringToFront();
        }

        private void RbtnTeamFeasibility_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDTeamFeasbility NPDTeamFeasbility = new FrmNPDTeamFeasbility();
            splitContainer1.Panel2.Controls.Clear();
            NPDTeamFeasbility.TopLevel = false;
            NPDTeamFeasbility.Parent = this.splitContainer1.Panel2;
            NPDTeamFeasbility.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NPDTeamFeasbility);
            NPDTeamFeasbility.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDTeamFeasbility.Width)) / 2), 0);
            NPDTeamFeasbility.WindowState = FormWindowState.Normal;
            NPDTeamFeasbility.StartPosition = FormStartPosition.CenterParent;
            NPDTeamFeasbility.Show();
            NPDTeamFeasbility.BringToFront();
        }

        private void RbtnTiming_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmTimingPlan Timingplan = new FrmTimingPlan();
            splitContainer1.Panel2.Controls.Clear();
            Timingplan.TopLevel = false;
            Timingplan.Parent = this.splitContainer1.Panel2;
            Timingplan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Timingplan);
            Timingplan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Timingplan.Width)) / 2), 0);
            Timingplan.WindowState = FormWindowState.Normal;
            Timingplan.StartPosition = FormStartPosition.CenterParent;
            Timingplan.Show();
            Timingplan.BringToFront();
        }

        private void RbtnOrdReviewCheck_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmOrderReviewCheckList FrmOrderReviewCheck = new FrmOrderReviewCheckList();
            splitContainer1.Panel2.Controls.Clear();
            FrmOrderReviewCheck.TopLevel = false;
            FrmOrderReviewCheck.Parent = this.splitContainer1.Panel2;
            FrmOrderReviewCheck.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmOrderReviewCheck);
            FrmOrderReviewCheck.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmOrderReviewCheck.Width)) / 2), 0);
            FrmOrderReviewCheck.WindowState = FormWindowState.Normal;
            FrmOrderReviewCheck.StartPosition = FormStartPosition.CenterParent;
            FrmOrderReviewCheck.Show();
            FrmOrderReviewCheck.BringToFront();
        }

        private void RbtnAPQP_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmAPQP APQP = new FrmAPQP();
            splitContainer1.Panel2.Controls.Clear();
            APQP.TopLevel = false;
            APQP.Parent = this.splitContainer1.Panel2;
            APQP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(APQP);
            APQP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(APQP.Width)) / 2), 0);
            APQP.WindowState = FormWindowState.Normal;
            APQP.StartPosition = FormStartPosition.CenterParent;
            APQP.Show();
            APQP.BringToFront();
        }

        private void RbtnNET_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNETG NETG = new FrmNETG();
            splitContainer1.Panel2.Controls.Clear();
            NETG.TopLevel = false;
            NETG.Parent = this.splitContainer1.Panel2;
            NETG.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NETG);
            NETG.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NETG.Width)) / 2), 0);
            NETG.WindowState = FormWindowState.Normal;
            NETG.StartPosition = FormStartPosition.CenterParent;
            NETG.Show();
            NETG.BringToFront();
        }

        private void RbtnTeam_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDTeamFeasbility NPDTeamFeasbility = new FrmNPDTeamFeasbility();
            splitContainer1.Panel2.Controls.Clear();
            NPDTeamFeasbility.TopLevel = false;
            NPDTeamFeasbility.Parent = this.splitContainer1.Panel2;
            NPDTeamFeasbility.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NPDTeamFeasbility);
            NPDTeamFeasbility.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDTeamFeasbility.Width)) / 2), 0);
            NPDTeamFeasbility.WindowState = FormWindowState.Normal;
            NPDTeamFeasbility.StartPosition = FormStartPosition.CenterParent;
            NPDTeamFeasbility.Show();
            NPDTeamFeasbility.BringToFront();
        }

        private void RbtnSpecialCharacteristics_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmProcessSpecialChar ProcessSpecialChar = new FrmProcessSpecialChar();
            splitContainer1.Panel2.Controls.Clear();
            ProcessSpecialChar.TopLevel = false;
            ProcessSpecialChar.Parent = this.splitContainer1.Panel2;
            ProcessSpecialChar.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessSpecialChar);
            ProcessSpecialChar.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessSpecialChar.Width)) / 2), 0);
            ProcessSpecialChar.WindowState = FormWindowState.Normal;
            ProcessSpecialChar.StartPosition = FormStartPosition.CenterParent;
            ProcessSpecialChar.Show();
            ProcessSpecialChar.BringToFront();
        }

        private void RbtnFailureMode_Click_1(object sender, EventArgs e)
        {

        }

        private void RbtnPS_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPackingStandard PackingStandard = new FrmPackingStandard();
            splitContainer1.Panel2.Controls.Clear();
            PackingStandard.TopLevel = false;
            PackingStandard.Parent = this.splitContainer1.Panel2;
            PackingStandard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PackingStandard);
            PackingStandard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PackingStandard.Width)) / 2), 0);
            PackingStandard.WindowState = FormWindowState.Normal;
            PackingStandard.StartPosition = FormStartPosition.CenterParent;
            PackingStandard.Show();
            PackingStandard.BringToFront();
        }

        private void RbtnCharacteristicMatrix_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCharacteristicMatrix CharacteristicMatrix = new FrmCharacteristicMatrix();
            splitContainer1.Panel2.Controls.Clear();
            CharacteristicMatrix.TopLevel = false;
            CharacteristicMatrix.Parent = this.splitContainer1.Panel2;
            CharacteristicMatrix.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CharacteristicMatrix);
            CharacteristicMatrix.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CharacteristicMatrix.Width)) / 2), 0);
            CharacteristicMatrix.WindowState = FormWindowState.Normal;
            CharacteristicMatrix.StartPosition = FormStartPosition.CenterParent;
            CharacteristicMatrix.Show();
            CharacteristicMatrix.BringToFront();
        }

        private void RbtnPFMEA_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmFMEA FMEA = new FrmFMEA();
            splitContainer1.Panel2.Controls.Clear();
            FMEA.TopLevel = false;
            FMEA.Parent = this.splitContainer1.Panel2;
            FMEA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FMEA);
            FMEA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FMEA.Width)) / 2), 0);
            FMEA.WindowState = FormWindowState.Normal;
            FMEA.StartPosition = FormStartPosition.CenterParent;
            FMEA.Show();
            FMEA.BringToFront();
        }

        private void RbtnPLCP_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPLCP PLCP = new FrmPLCP();
            splitContainer1.Panel2.Controls.Clear();
            PLCP.TopLevel = false;
            PLCP.Parent = this.splitContainer1.Panel2;
            PLCP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PLCP);
            PLCP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PLCP.Width)) / 2), 0);
            PLCP.WindowState = FormWindowState.Normal;
            PLCP.StartPosition = FormStartPosition.CenterParent;
            PLCP.Show();
            PLCP.BringToFront();
        }

        private void RbtnSPCL_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmStatisticalProcessCtrl StatisticalProcessCtrl = new FrmStatisticalProcessCtrl();
            splitContainer1.Panel2.Controls.Clear();
            StatisticalProcessCtrl.TopLevel = false;
            StatisticalProcessCtrl.Parent = this.splitContainer1.Panel2;
            StatisticalProcessCtrl.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StatisticalProcessCtrl);
            StatisticalProcessCtrl.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StatisticalProcessCtrl.Width)) / 2), 0);
            StatisticalProcessCtrl.WindowState = FormWindowState.Normal;
            StatisticalProcessCtrl.StartPosition = FormStartPosition.CenterParent;
            StatisticalProcessCtrl.Show();
            StatisticalProcessCtrl.BringToFront();
        }

        private void RbtnMeasurementSystemAnalysisplan_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMeasurementSysPlan MeasurementSysPlan = new FrmMeasurementSysPlan();
            splitContainer1.Panel2.Controls.Clear();
            MeasurementSysPlan.TopLevel = false;
            MeasurementSysPlan.Parent = this.splitContainer1.Panel2;
            MeasurementSysPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MeasurementSysPlan);
            MeasurementSysPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MeasurementSysPlan.Width)) / 2), 0);
            MeasurementSysPlan.WindowState = FormWindowState.Normal;
            MeasurementSysPlan.StartPosition = FormStartPosition.CenterParent;
            MeasurementSysPlan.Show();
            MeasurementSysPlan.BringToFront();
        }

        private void RbtnProcessValidation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPV PV = new FrmPV();
            splitContainer1.Panel2.Controls.Clear();
            PV.TopLevel = false;
            PV.Parent = this.splitContainer1.Panel2;
            PV.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PV);
            PV.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PV.Width)) / 2), 0);
            PV.WindowState = FormWindowState.Normal;
            PV.StartPosition = FormStartPosition.CenterParent;
            PV.Show();
            PV.BringToFront();
        }

        private void RbtnOperationStandard_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmOperationStandard OperationStandard = new FrmOperationStandard();
            splitContainer1.Panel2.Controls.Clear();
            OperationStandard.TopLevel = false;
            OperationStandard.Parent = this.splitContainer1.Panel2;
            OperationStandard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OperationStandard);
            OperationStandard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OperationStandard.Width)) / 2), 0);
            OperationStandard.WindowState = FormWindowState.Normal;
            OperationStandard.StartPosition = FormStartPosition.CenterParent;
            OperationStandard.Show();
            OperationStandard.BringToFront();
        }

        private void RbtnPE_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPackingEvaluation PackingEvaluation = new FrmPackingEvaluation();
            splitContainer1.Panel2.Controls.Clear();
            PackingEvaluation.TopLevel = false;
            PackingEvaluation.Parent = this.splitContainer1.Panel2;
            PackingEvaluation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PackingEvaluation);
            PackingEvaluation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PackingEvaluation.Width)) / 2), 0);
            PackingEvaluation.WindowState = FormWindowState.Normal;
            PackingEvaluation.StartPosition = FormStartPosition.CenterParent;
            PackingEvaluation.Show();
            PackingEvaluation.BringToFront();
        }

        private void RbtnAPQPMeasurable_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmAPQPMeasurables APQPMeasurables = new FrmAPQPMeasurables();
            splitContainer1.Panel2.Controls.Clear();
            APQPMeasurables.TopLevel = false;
            APQPMeasurables.Parent = this.splitContainer1.Panel2;
            APQPMeasurables.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(APQPMeasurables);
            APQPMeasurables.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(APQPMeasurables.Width)) / 2), 0);
            APQPMeasurables.WindowState = FormWindowState.Normal;
            APQPMeasurables.StartPosition = FormStartPosition.CenterParent;
            APQPMeasurables.Show();
            APQPMeasurables.BringToFront();
        }

        private void RbtnThingsGoneRight_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmThingsGoneRight ThingsGoneRight = new FrmThingsGoneRight();
            splitContainer1.Panel2.Controls.Clear();
            ThingsGoneRight.TopLevel = false;
            ThingsGoneRight.Parent = this.splitContainer1.Panel2;
            ThingsGoneRight.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ThingsGoneRight);
            ThingsGoneRight.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ThingsGoneRight.Width)) / 2), 0);
            ThingsGoneRight.WindowState = FormWindowState.Normal;
            ThingsGoneRight.StartPosition = FormStartPosition.CenterParent;
            ThingsGoneRight.Show();
            ThingsGoneRight.BringToFront();
        }

        private void RbtnQualityPlanningTimeOff_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmQPS QPS = new FrmQPS();
            splitContainer1.Panel2.Controls.Clear();
            QPS.TopLevel = false;
            QPS.Parent = this.splitContainer1.Panel2;
            QPS.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QPS);
            QPS.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QPS.Width)) / 2), 0);
            QPS.WindowState = FormWindowState.Normal;
            QPS.StartPosition = FormStartPosition.CenterParent;
            QPS.Show();
            QPS.BringToFront();
        }

        private void RbtnPLCPApproval_Click(object sender, EventArgs e)
        {
            ControlsMin();
            PLCPApproval Approval = new PLCPApproval();
            splitContainer1.Panel2.Controls.Clear();
            Approval.TopLevel = false;
            Approval.Parent = this.splitContainer1.Panel2;
            Approval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Approval);
            Approval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Approval.Width)) / 2), 0);
            Approval.WindowState = FormWindowState.Normal;
            Approval.StartPosition = FormStartPosition.CenterParent;
            Approval.Show();
            Approval.BringToFront();
        }

        private void RbtnQPSApproval_Click(object sender, EventArgs e)
        {
            ControlsMin();
            QPSApproval QPSApp = new QPSApproval();
            splitContainer1.Panel2.Controls.Clear();
            QPSApp.TopLevel = false;
            QPSApp.Parent = this.splitContainer1.Panel2;
            QPSApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QPSApp);
            QPSApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QPSApp.Width)) / 2), 0);
            QPSApp.WindowState = FormWindowState.Normal;
            QPSApp.StartPosition = FormStartPosition.CenterParent;
            QPSApp.Show();
            QPSApp.BringToFront();
        }

        private void RbtnPartSubWarrant_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPartSubmissionWarranty PartSubmissionWarranty = new FrmPartSubmissionWarranty();
            splitContainer1.Panel2.Controls.Clear();
            PartSubmissionWarranty.TopLevel = false;
            PartSubmissionWarranty.Parent = this.splitContainer1.Panel2;
            PartSubmissionWarranty.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartSubmissionWarranty);
            PartSubmissionWarranty.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartSubmissionWarranty.Width)) / 2), 0);
            PartSubmissionWarranty.WindowState = FormWindowState.Normal;
            PartSubmissionWarranty.StartPosition = FormStartPosition.CenterParent;
            PartSubmissionWarranty.Show();
            PartSubmissionWarranty.BringToFront();
        }

        private void RbtnPPAP_Click(object sender, EventArgs e)
        {
             ControlsMin();
            FrmCheckingAidsList CheckingAidsList = new FrmCheckingAidsList();
            splitContainer1.Panel2.Controls.Clear();
            CheckingAidsList.TopLevel = false;
            CheckingAidsList.Parent = this.splitContainer1.Panel2;
            CheckingAidsList.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CheckingAidsList);
            CheckingAidsList.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CheckingAidsList.Width)) / 2), 0);
            CheckingAidsList.WindowState = FormWindowState.Normal;
            CheckingAidsList.StartPosition = FormStartPosition.CenterParent;
            CheckingAidsList.Show();
            CheckingAidsList.BringToFront();
        }

        private void RbtnPPAPCheckList_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPPAPCheckList PPAPCheckList = new FrmPPAPCheckList();
            splitContainer1.Panel2.Controls.Clear();
            PPAPCheckList.TopLevel = false;
            PPAPCheckList.Parent = this.splitContainer1.Panel2;
            PPAPCheckList.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PPAPCheckList);
            PPAPCheckList.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PPAPCheckList.Width)) / 2), 0);
            PPAPCheckList.WindowState = FormWindowState.Normal;
            PPAPCheckList.StartPosition = FormStartPosition.CenterParent;
            PPAPCheckList.Show();
            PPAPCheckList.BringToFront();
        }

        private void RbtnBOM_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            FrmBillOfMaterial BillOfMaterial = new FrmBillOfMaterial();
            splitContainer1.Panel2.Controls.Clear();
            BillOfMaterial.TopLevel = false;
            BillOfMaterial.Parent = this.splitContainer1.Panel2;
            BillOfMaterial.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BillOfMaterial);
            BillOfMaterial.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BillOfMaterial.Width)) / 2), 0);
            BillOfMaterial.WindowState = FormWindowState.Normal;
            BillOfMaterial.StartPosition = FormStartPosition.CenterParent;
            BillOfMaterial.Show();
            BillOfMaterial.BringToFront();
        }

        private void RbtnMouldingSpec_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMouldingSpecification MouldingSpecification = new FrmMouldingSpecification();
            splitContainer1.Panel2.Controls.Clear();
            MouldingSpecification.TopLevel = false;
            MouldingSpecification.Parent = this.splitContainer1.Panel2;
            MouldingSpecification.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MouldingSpecification);
            MouldingSpecification.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MouldingSpecification.Width)) / 2), 0);
            MouldingSpecification.WindowState = FormWindowState.Normal;
            MouldingSpecification.StartPosition = FormStartPosition.CenterParent;
            MouldingSpecification.Show();
            MouldingSpecification.BringToFront();
        }

        private void RbtnDocumentation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmDocumentation Documentation = new FrmDocumentation();
            splitContainer1.Panel2.Controls.Clear();
            Documentation.TopLevel = false;
            Documentation.Parent = this.splitContainer1.Panel2;
            Documentation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Documentation);
            Documentation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Documentation.Width)) / 2), 0);
            Documentation.WindowState = FormWindowState.Normal;
            Documentation.StartPosition = FormStartPosition.CenterParent;
            Documentation.Show();
            Documentation.BringToFront();
        }

        private void RbtnProductQuality_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmProductQuality ProductQuality = new FrmProductQuality();
            splitContainer1.Panel2.Controls.Clear();
            ProductQuality.TopLevel = false;
            ProductQuality.Parent = this.splitContainer1.Panel2;
            ProductQuality.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductQuality);
            ProductQuality.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductQuality.Width)) / 2), 0);
            ProductQuality.WindowState = FormWindowState.Normal;
            ProductQuality.StartPosition = FormStartPosition.CenterParent;
            ProductQuality.Show();
            ProductQuality.BringToFront();
        }

        private void RbtnTimingPlan_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmTimingPlanToolingandGauges TimingPlanToolingandGauges = new FrmTimingPlanToolingandGauges();
            splitContainer1.Panel2.Controls.Clear();
            TimingPlanToolingandGauges.TopLevel = false;
            TimingPlanToolingandGauges.Parent = this.splitContainer1.Panel2;
            TimingPlanToolingandGauges.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TimingPlanToolingandGauges);
            TimingPlanToolingandGauges.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TimingPlanToolingandGauges.Width)) / 2), 0);
            TimingPlanToolingandGauges.WindowState = FormWindowState.Normal;
            TimingPlanToolingandGauges.StartPosition = FormStartPosition.CenterParent;
            TimingPlanToolingandGauges.Show();
            TimingPlanToolingandGauges.BringToFront();
        }

        private void RbtnQualityControl_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmQualityControl QualityControl = new FrmQualityControl();
            splitContainer1.Panel2.Controls.Clear();
            QualityControl.TopLevel = false;
            QualityControl.Parent = this.splitContainer1.Panel2;
            QualityControl.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QualityControl);
            QualityControl.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QualityControl.Width)) / 2), 0);
            QualityControl.WindowState = FormWindowState.Normal;
            QualityControl.StartPosition = FormStartPosition.CenterParent;
            QualityControl.Show();
            QualityControl.BringToFront();
        }

        private void RbtnIndustrialRubberProducts_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmIndustrial Industrial = new FrmIndustrial();
            splitContainer1.Panel2.Controls.Clear();
            Industrial.TopLevel = false;
            Industrial.Parent = this.splitContainer1.Panel2;
            Industrial.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Industrial);
            Industrial.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Industrial.Width)) / 2), 0);
            Industrial.WindowState = FormWindowState.Normal;
            Industrial.StartPosition = FormStartPosition.CenterParent;
            Industrial.Show();
            Industrial.BringToFront();
        }

        private void RbtnLaboratoryQualityManual_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmQualityManual QualityManual = new FrmQualityManual();
            splitContainer1.Panel2.Controls.Clear();
            QualityManual.TopLevel = false;
            QualityManual.Parent = this.splitContainer1.Panel2;
            QualityManual.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QualityManual);
            QualityManual.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QualityManual.Width)) / 2), 0);
            QualityManual.WindowState = FormWindowState.Normal;
            QualityManual.StartPosition = FormStartPosition.CenterParent;
            QualityManual.Show();
            QualityManual.BringToFront();
        }

        private void RbtnRFQ_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnRFQM1_Click(object sender, EventArgs e)
        {
            FrmReqForQuot ReqForQuot = new FrmReqForQuot();
            ReqForQuot.WindowState = FormWindowState.Maximized;
            ReqForQuot.Show();
            ReqForQuot.BringToFront();
        }

        private void RbtnRFQApproval_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmRFQApproval RFQApproval = new FrmRFQApproval();
            splitContainer1.Panel2.Controls.Clear();
            RFQApproval.TopLevel = false;
            RFQApproval.Parent = this.splitContainer1.Panel2;
            RFQApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RFQApproval);
            RFQApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RFQApproval.Width)) / 2), 0);
            RFQApproval.WindowState = FormWindowState.Normal;
            RFQApproval.StartPosition = FormStartPosition.CenterParent;
            RFQApproval.Show();
            RFQApproval.BringToFront();
        }

        private void RbtnRFQReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmRFQReport RFQReport = new FrmRFQReport();
            splitContainer1.Panel2.Controls.Clear();
            RFQReport.TopLevel = false;
            RFQReport.Parent = this.splitContainer1.Panel2;
            RFQReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RFQReport);
            RFQReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RFQReport.Width)) / 2), 0);
            RFQReport.WindowState = FormWindowState.Normal;
            RFQReport.StartPosition = FormStartPosition.CenterParent;
            RFQReport.Show();
            RFQReport.BringToFront();
        }

        private void RbtnFMEAREP_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PFMEA", "Tbl_NPDProcessFMEAHd", "Reports\\PFMEA.rpt", "EntryNo", "EntryNo", "Reports\\PFMEA.rpt", "EntryDate", "", 0, "EntryNo", 0, 0, 0, "", "", "", "", 0, "PFMEA Report", 1, "");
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

        private void RbtnCustomerReq_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmCustomerSpecificReq CustomerSpec = new FrmCustomerSpecificReq();
            //splitContainer1.Panel2.Controls.Clear();
            //CustomerSpec.TopLevel = false;
            //CustomerSpec.Parent = this.splitContainer1.Panel2;
            //CustomerSpec.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(CustomerSpec);
            //CustomerSpec.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerSpec.Width)) / 2), 0);
            //CustomerSpec.WindowState = FormWindowState.Normal;
            //CustomerSpec.StartPosition = FormStartPosition.CenterParent;
            //CustomerSpec.Show();
            //CustomerSpec.BringToFront();
        }

        private void RbtnCustomerSatisfaction_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmCustomerSatisfication Customersatis = new FrmCustomerSatisfication();
            //splitContainer1.Panel2.Controls.Clear();
            //Customersatis.TopLevel = false;
            //Customersatis.Parent = this.splitContainer1.Panel2;
            //Customersatis.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Customersatis);
            //Customersatis.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Customersatis.Width)) / 2), 0);
            //Customersatis.WindowState = FormWindowState.Normal;
            //Customersatis.StartPosition = FormStartPosition.CenterParent;
            //Customersatis.Show();
            //Customersatis.BringToFront();
        }

        private void RbtnCustomize1_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCustomerSpecificReq CustomerSpec = new FrmCustomerSpecificReq();
            splitContainer1.Panel2.Controls.Clear();
            CustomerSpec.TopLevel = false;
            CustomerSpec.Parent = this.splitContainer1.Panel2;
            CustomerSpec.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerSpec);
            CustomerSpec.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerSpec.Width)) / 2), 0);
            CustomerSpec.WindowState = FormWindowState.Normal;
            CustomerSpec.StartPosition = FormStartPosition.CenterParent;
            CustomerSpec.Show();
            CustomerSpec.BringToFront();
        }

        private void RbtnCustomize2_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCustomerSatisfication Customersatis = new FrmCustomerSatisfication();
            splitContainer1.Panel2.Controls.Clear();
            Customersatis.TopLevel = false;
            Customersatis.Parent = this.splitContainer1.Panel2;
            Customersatis.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Customersatis);
            Customersatis.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Customersatis.Width)) / 2), 0);
            Customersatis.WindowState = FormWindowState.Normal;
            Customersatis.StartPosition = FormStartPosition.CenterParent;
            Customersatis.Show();
            Customersatis.BringToFront();
        }

       

      
    

    }
}
