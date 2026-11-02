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
    public partial class FrmQualityMDInew : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        // Masters //



        //FrmJobOrder JobOrderDetails = new FrmJobOrder();
        //FrmJobCard JobCard = new FrmJobCard();
        
        //**//Transaction Screens//**//
        FrmReport Report = new FrmReport();
     
        FrmRepNew  RepNew = new FrmRepNew();
       
        public FrmQualityMDInew()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
            Report.Hide();
          
            
            RepNew.Hide();
          
           
         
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

        private void FrmQualityMDInew_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmQualityMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Quality -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnQuality.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
            //String itemdetails = SW.SWGet_Name("FinalProductRequsition", "Tbl_QualitySettingScreen", "FinalProductRequsition", "YES");
            //if (itemdetails == "YES")
            //{
            //    Rbn_FinalProductRequstion.Visible = true;
            //}
            //else
            //{
            //    Rbn_FinalProductRequstion.Visible = false;
            //}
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
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnMasterReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnMasterReport);
                        }
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnScreenPrintReport);
                        }
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryRep")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSummaryRep);
                        }
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnPendingReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnPendingReport);
                        }
                        //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton3")
                        //{
                        //    SW.SplitbuttonVisibleFalse(ribbonSplitButton3);
                        //}
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbnInspection")
                        {
                            SW.SplitbuttonVisibleFalse(RbnInspection);
                        }
                        //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnFinalInspReport")
                        //{
                        //    SW.SplitbuttonVisibleFalse(ribbonSplitButton2);
                        //}
                        
                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = false;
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
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnMasterReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMasterReport, Dt);
                        }
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnScreenPrintReport, Dt);
                        }
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryRep")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummaryRep, Dt);
                        }
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnPendingReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnPendingReport, Dt);
                        }
                        //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton3")
                        //{
                        //    SW.SplitbuttonVisibleTrue(ribbonSplitButton3, Dt);
                        //}
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbnInspection")
                        {
                            SW.SplitbuttonVisibleTrue(RbnInspection, Dt);
                        }
                         
                        //if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnFinalInspReport")
                        //{
                        //    SW.SplitbuttonVisibleTrue(ribbonSplitButton2, Dt);
                        //}
                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnQuality.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnQuality.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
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
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton)) ;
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

        private void tbtnReasonMaster_Click(object sender, EventArgs e)
        {

            frmReason ReasonMast = new frmReason();
            splitContainer1.Panel2.Controls.Clear();
            ReasonMast.TopLevel = false;
            ReasonMast.Parent = this.splitContainer1.Panel2;
            ReasonMast.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ReasonMast);
            ReasonMast.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ReasonMast.Width)) / 2), 0);
            ReasonMast.WindowState = FormWindowState.Normal;
            ReasonMast.StartPosition = FormStartPosition.CenterParent;
            ReasonMast.Show();
            ReasonMast.BringToFront();
        }

        private void RbtnItemSpecification_Click(object sender, EventArgs e)
        {

            FrmItemSpec ItemSpec = new FrmItemSpec();
            splitContainer1.Panel2.Controls.Clear();
            ItemSpec.TopLevel = false;
            ItemSpec.Parent = this.splitContainer1.Panel2;
            ItemSpec.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemSpec);
            ItemSpec.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemSpec.Width)) / 2), 0);
            ItemSpec.WindowState = FormWindowState.Normal;
            ItemSpec.StartPosition = FormStartPosition.CenterParent;
            ItemSpec.Show();
            ItemSpec.BringToFront();
        }

        private void RbtnReceivingInspection_Click(object sender, EventArgs e)
        {
            MdlAuto.StrSelectedTab = 0;
            FrmRecInsp ReceiveInsp = new FrmRecInsp();
            splitContainer1.Panel2.Controls.Clear();
            ReceiveInsp.TopLevel = false;
            ReceiveInsp.Parent = this.splitContainer1.Panel2;
            ReceiveInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ReceiveInsp);
            ReceiveInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ReceiveInsp.Width)) / 2), 0);
            ReceiveInsp.WindowState = FormWindowState.Normal;
            ReceiveInsp.StartPosition = FormStartPosition.CenterParent;
            ReceiveInsp.Show();
            ReceiveInsp.BringToFront();
        }

        private void RbtnSubcontractorInspection_Click(object sender, EventArgs e)
        {
            FrmSCInsp ScInsp = new FrmSCInsp();
            splitContainer1.Panel2.Controls.Clear();
            ScInsp.TopLevel = false;
            ScInsp.Parent = this.splitContainer1.Panel2;
            ScInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScInsp);
            ScInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScInsp.Width)) / 2), 0);
            ScInsp.WindowState = FormWindowState.Normal;
            ScInsp.StartPosition = FormStartPosition.CenterParent;
            ScInsp.Show();
            ScInsp.BringToFront();
        }

        private void RbtnFinalInspection_Click(object sender, EventArgs e)
        {

            FrmFinalInsp FinalInsp = new FrmFinalInsp();
            splitContainer1.Panel2.Controls.Clear();
            FinalInsp.TopLevel = false;
            FinalInsp.Parent = this.splitContainer1.Panel2;
            FinalInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalInsp);
            FinalInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalInsp.Width)) / 2), 0);
            FinalInsp.WindowState = FormWindowState.Normal;
            FinalInsp.StartPosition = FormStartPosition.CenterParent;
            FinalInsp.Show();
            FinalInsp.BringToFront();
        }

        private void RbtnSupplierInspectionReport_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("Inspection", "TBL_SUPPINSPHD", "Reports\\SuppInspection.rpt", "InspNo", "Inspection No", "Reports\\SuppInspection.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "SuppCode", "Supplier Code", "ItemCode", "Item Code", 0, "Supplier Inspection", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();


            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("Inspection", "TBL_SUPPINSPHD", "Reports\\SuppInspectionNew.rpt", "InspNo", "Inspection No", "Reports\\SuppInspectionNew.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "SuppCode", "Supplier Code", "ItemCode", "Item Code", 0, "Supplier Inspection", 1);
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

        private void RbtnInspectionPendingReport_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SuppInspPnd", "VIWSUPPGRNPND", "Reports\\SupInspPnd.rpt", "LocationCode", "Location Code", "Reports\\SupInspPnd.rpt", "", "", 0, "", 0, 1, 0, "SupplierCode", "Supplier Code", "", "", 0, "Supplier Inspection Pending", 1);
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

        private void rbnbtnIstrument_Click(object sender, EventArgs e)
        {

            FrmInstrument Istrument = new FrmInstrument();
            splitContainer1.Panel2.Controls.Clear();
            Istrument.TopLevel = false;
            Istrument.Parent = this.splitContainer1.Panel2;
            Istrument.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Istrument);
            Istrument.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Istrument.Width)) / 2), 0);
            Istrument.WindowState = FormWindowState.Normal;
            Istrument.StartPosition = FormStartPosition.CenterParent;
            Istrument.Show();
            Istrument.BringToFront();
        }

        private void rbnJig_Click(object sender, EventArgs e)
        {

            FrmFixture jigFix = new FrmFixture();
            splitContainer1.Panel2.Controls.Clear();
            jigFix.TopLevel = false;
            jigFix.Parent = this.splitContainer1.Panel2;
            jigFix.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(jigFix);
            jigFix.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(jigFix.Width)) / 2), 0);
            jigFix.WindowState = FormWindowState.Normal;
            jigFix.StartPosition = FormStartPosition.CenterParent;
            jigFix.Show();
            jigFix.BringToFront();
        }

        private void rbnbtnGauge_Click(object sender, EventArgs e)
        {
            FrmGauge Gauge = new FrmGauge();
            splitContainer1.Panel2.Controls.Clear();
            Gauge.TopLevel = false;
            Gauge.Parent = this.splitContainer1.Panel2;
            Gauge.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Gauge);
            Gauge.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Gauge.Width)) / 2), 0);
            Gauge.WindowState = FormWindowState.Normal;
            Gauge.StartPosition = FormStartPosition.CenterParent;
            Gauge.Show();
            Gauge.BringToFront();
        }

        private void rbnbtnCaliEntry_Click(object sender, EventArgs e)
        {
            FrmCaliEntry CaliEntry = new FrmCaliEntry();
            splitContainer1.Panel2.Controls.Clear();
            CaliEntry.TopLevel = false;
            CaliEntry.Parent = this.splitContainer1.Panel2;
            CaliEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CaliEntry);
            CaliEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CaliEntry.Width)) / 2), 0);
            CaliEntry.WindowState = FormWindowState.Normal;
            CaliEntry.StartPosition = FormStartPosition.CenterParent;
            CaliEntry.Show();
            CaliEntry.BringToFront();
        }

        private void rbnbtnCaliEntRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CaliEntry", "Tbl_CaliEntry", "Reports//CaliEntry.rpt", "LocationCode", "Location Code", "Reports//CaliEntry.rpt", "", "", 0, "EntDate", 0, 1, 0, "EntryNo", "Entry No", "", "", 0, "Calibaration Entry", 1);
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

        private void rbnbtnQualityRating_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnInspectionSummary_Click(object sender, EventArgs e)
        {
            FrmRecInspRpt InspRpt = new FrmRecInspRpt();
            splitContainer1.Panel2.Controls.Clear();
            InspRpt.TopLevel = false;
            InspRpt.Parent = this.splitContainer1.Panel2;
            InspRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InspRpt);
            InspRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InspRpt.Width)) / 2), 0);
            InspRpt.WindowState = FormWindowState.Normal;
            InspRpt.StartPosition = FormStartPosition.CenterParent;
            InspRpt.Show();
            InspRpt.BringToFront();

        }

        private void RbBtnInProcess_Click(object sender, EventArgs e)
        {
            FrmInpInsp InprocessInsp = new FrmInpInsp();
            splitContainer1.Panel2.Controls.Clear();
            InprocessInsp.TopLevel = false;
            InprocessInsp.Parent = this.splitContainer1.Panel2;
            InprocessInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InprocessInsp);
            InprocessInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InprocessInsp.Width)) / 2), 0);
            InprocessInsp.WindowState = FormWindowState.Normal;
            InprocessInsp.StartPosition = FormStartPosition.CenterParent;
            InprocessInsp.Show();
            InprocessInsp.BringToFront();

        }

        private void RbBtnMatRetInsp_Click(object sender, EventArgs e)
        {
            FrmMatReturnInspection MatRetInsp = new FrmMatReturnInspection();
            splitContainer1.Panel2.Controls.Clear();
            MatRetInsp.TopLevel = false;
            MatRetInsp.Parent = this.splitContainer1.Panel2;
            MatRetInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatRetInsp);
            MatRetInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatRetInsp.Width)) / 2), 0);
            MatRetInsp.WindowState = FormWindowState.Normal;
            MatRetInsp.StartPosition = FormStartPosition.CenterParent;
            MatRetInsp.Show();
            MatRetInsp.BringToFront();
        }

        private void rbnbtnMatRetSummRpt_Click(object sender, EventArgs e)
        {

            FrmMatRetSum MatRetSum = new FrmMatRetSum();
            splitContainer1.Panel2.Controls.Clear();
            MatRetSum.TopLevel = false;
            MatRetSum.Parent = this.splitContainer1.Panel2;
            MatRetSum.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatRetSum);
            MatRetSum.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatRetSum.Width)) / 2), 0);
            MatRetSum.WindowState = FormWindowState.Normal;
            MatRetSum.StartPosition = FormStartPosition.CenterParent;
            MatRetSum.Show();
            MatRetSum.BringToFront();

        }

        private void RbtnQSummaryReport_Click(object sender, EventArgs e)
        {
            //FrmSummaryRpts ScInspRpt = new FrmSummaryRpts();
            //splitContainer1.Panel2.Controls.Clear();
            //ScInspRpt.TopLevel = false;
            //ScInspRpt.Parent = this.splitContainer1.Panel2;
            //ScInspRpt.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(ScInspRpt);
            //ScInspRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScInspRpt.Width)) / 2), 0);
            //ScInspRpt.WindowState = FormWindowState.Normal;
            //ScInspRpt.StartPosition = FormStartPosition.CenterParent;
            //ScInspRpt.Show();
            //ScInspRpt.BringToFront();       

        }

        private void RbtnRetInsReport_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("MaterialReturnInsp", "Tbl_MatReturnInspHd", "Reports\\MaterialReturnInsp.rpt", "InspectionNo", "Inspection No", "Reports\\MaterialReturnInsp.rpt", "InspectionDt", "", 0, "InspectionDate", 0, 0, 0, "", "", "", "", 0, "Material Return Inspection Details", 0);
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

        private void RbtnGauge_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("GaugeDet", "Tbl_Gauge", "Reports\\GaugeDetails.rpt", "GaugeCode", "Gauge Code", "Reports\\GaugeDetails.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Gauge Details", 0);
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

        private void RbtnInstrument_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("InstrumentDet", "Tbl_Instrument", "Reports\\InstrumentDetails.rpt", "InstrumentCode", "Instrument Code", "Reports\\InstrumentDetails.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Instrument Details", 0);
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

        private void RbtnSupplier_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnSubContractor_Click(object sender, EventArgs e)
        {
        }

        private void RbtnItemSpec_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ItemSpec", "Tbl_ItemSpecification", "Reports\\ItemSpec.rpt", "ItemCode", "Item Code", "Reports\\ItemSpec.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Item Specification Report", 0);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void rbnbtnSCIns_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCInspection", "Tbl_SCInspHD", "Reports\\SubConInspection.rpt", "InspNo", "Inspection No", "Reports\\SubConInspection.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "SCName", "Subcontractor Name", "ProdName", "Item Name", 0, "Subcontractor Inspection", 1);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();

            ////ControlsMin();
            ////splitContainer1.Panel2.Controls.Clear();
            ////ReportAssign("SCInspection", "Tbl_SCInspHD", "Reports\\SubConInspectionnew.rpt", "InspNo", "Inspection No", "Reports\\SubConInspectionnew.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "SCName", "Subcontractor Name", "ProdName", "Item Name", 0, "Subcontractor Inspection", 1);
            ////RepNew.MdiParent = this;
            ////RepNew.TopLevel = false;
            ////RepNew.Dock = DockStyle.None;
            ////splitContainer1.Panel2.Controls.Add(RepNew);
            ////RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            ////RepNew.WindowState = FormWindowState.Normal;
            ////RepNew.Show();
            ////RepNew.BringToFront();
            ////RepNew.FormActivated();
        }

        private void rbnbtnInspending_Click(object sender, EventArgs e)
        {
             
        }

        private void RbtnMatRetInspSummary_Click(object sender, EventArgs e)
        {

            //FrmMatRetInsSum MatRetInsSum = new FrmMatRetInsSum();
            //splitContainer1.Panel2.Controls.Clear();
            //MatRetInsSum.TopLevel = false;
            //MatRetInsSum.Parent = this.splitContainer1.Panel2;
            //MatRetInsSum.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(MatRetInsSum);
            //MatRetInsSum.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatRetInsSum.Width)) / 2), 0);
            //MatRetInsSum.WindowState = FormWindowState.Normal;
            //MatRetInsSum.StartPosition = FormStartPosition.CenterParent;
            //MatRetInsSum.Show();
            //MatRetInsSum.BringToFront();

        }

        private void rbtnSalesRetInsp_Click(object sender, EventArgs e)
        {

            ControlsMin();
            FrmSalesReturnInsp SalRetInsp = new FrmSalesReturnInsp();
            splitContainer1.Panel2.Controls.Clear();
            SalRetInsp.TopLevel = false;
            SalRetInsp.Parent = this.splitContainer1.Panel2;
            SalRetInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalRetInsp);
            SalRetInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalRetInsp.Width)) / 2), 0);
            SalRetInsp.WindowState = FormWindowState.Normal;
            SalRetInsp.StartPosition = FormStartPosition.CenterParent;
            SalRetInsp.Show();
            SalRetInsp.BringToFront();

        }

        private void RbtnformRElease_Click(object sender, EventArgs e)
        {
            ControlsMin();
            ReleaseScreen Release = new ReleaseScreen();

            splitContainer1.Panel2.Controls.Clear();
            Release.TopLevel = false;
            Release.Parent = this.splitContainer1.Panel2;
            Release.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Release);
            Release.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Release.Width)) / 2), 0);
            Release.WindowState = FormWindowState.Normal;
            Release.StartPosition = FormStartPosition.CenterParent;
            Release.Show();
            Release.BringToFront();
        }

        private void RbtnScrapReport_Click(object sender, EventArgs e)
        {
            

        }

        private void RbtnSuppRecInsp_Click(object sender, EventArgs e)
        {

            FrmCustInsp CustInsp = new FrmCustInsp();
            splitContainer1.Panel2.Controls.Clear();
            CustInsp.TopLevel = false;
            CustInsp.Parent = this.splitContainer1.Panel2;
            CustInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustInsp);
            CustInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustInsp.Width)) / 2), 0);
            CustInsp.WindowState = FormWindowState.Normal;
            CustInsp.StartPosition = FormStartPosition.CenterParent;
            CustInsp.Show();
            CustInsp.BringToFront();
        }

        private void RbtnCalibrationReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnScrapApp_Click(object sender, EventArgs e)
        {
            FrmScrapApp ScrapApp = new FrmScrapApp();
            splitContainer1.Panel2.Controls.Clear();
            ScrapApp.TopLevel = false;
            ScrapApp.Parent = this.splitContainer1.Panel2;
            ScrapApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScrapApp);
            ScrapApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScrapApp.Width)) / 2), 0);
            ScrapApp.WindowState = FormWindowState.Normal;
            ScrapApp.StartPosition = FormStartPosition.CenterParent;
            ScrapApp.Show();
            ScrapApp.BringToFront();
        }


        private void RbtnFinalInspReport_Click(object sender, EventArgs e)
        {
          
        }

        private void RbtnInProcessInspection_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnInstrumentGaugeRpt_Click(object sender, EventArgs e)
        {
            FrmInstrumentGaugeRpt InstrumentGaugeRpt = new FrmInstrumentGaugeRpt();
            splitContainer1.Panel2.Controls.Clear();
            InstrumentGaugeRpt.TopLevel = false;
            InstrumentGaugeRpt.Parent = this.splitContainer1.Panel2;
            InstrumentGaugeRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InstrumentGaugeRpt);
            InstrumentGaugeRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InstrumentGaugeRpt.Width)) / 2), 0);
            InstrumentGaugeRpt.WindowState = FormWindowState.Normal;
            InstrumentGaugeRpt.StartPosition = FormStartPosition.CenterParent;
            InstrumentGaugeRpt.Show();
            InstrumentGaugeRpt.BringToFront();
        }

        private void RbtnFlashReport_Click(object sender, EventArgs e)
        {
            FrmFlashReport FlashRpt = new FrmFlashReport();
            splitContainer1.Panel2.Controls.Clear();
            FlashRpt.TopLevel = false;
            FlashRpt.Parent = this.splitContainer1.Panel2;
            FlashRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FlashRpt);
            FlashRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FlashRpt.Width)) / 2), 0);
            FlashRpt.WindowState = FormWindowState.Normal;
            FlashRpt.StartPosition = FormStartPosition.CenterParent;
            FlashRpt.Show();
            FlashRpt.BringToFront();
        }

        private void RbtnInternalInspection_Click(object sender, EventArgs e)
        {
            FrmInternalFinalInspection InternalFinalInsp = new FrmInternalFinalInspection();
            splitContainer1.Panel2.Controls.Clear();
            InternalFinalInsp.TopLevel = false;
            InternalFinalInsp.Parent = this.splitContainer1.Panel2;
            InternalFinalInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InternalFinalInsp);
            InternalFinalInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InternalFinalInsp.Width)) / 2), 0);
            InternalFinalInsp.WindowState = FormWindowState.Normal;
            InternalFinalInsp.StartPosition = FormStartPosition.CenterParent;
            InternalFinalInsp.Show();
            InternalFinalInsp.BringToFront();
        }

        private void RbtnFlashRptSC_Click(object sender, EventArgs e)
        {
            FrnFlashSC InstrumentGaugeRpt = new FrnFlashSC();
            splitContainer1.Panel2.Controls.Clear();
            InstrumentGaugeRpt.TopLevel = false;
            InstrumentGaugeRpt.Parent = this.splitContainer1.Panel2;
            InstrumentGaugeRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InstrumentGaugeRpt);
            InstrumentGaugeRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InstrumentGaugeRpt.Width)) / 2), 0);
            InstrumentGaugeRpt.WindowState = FormWindowState.Normal;
            InstrumentGaugeRpt.StartPosition = FormStartPosition.CenterParent;
            InstrumentGaugeRpt.Show();
            InstrumentGaugeRpt.BringToFront();
        }

        private void RbnQuality_RibbonEvent(object sender, C1.Win.C1Ribbon.RibbonEventArgs e)
        {

        }

        private void RbtnPPM_Click(object sender, EventArgs e)
        {
          
        }

        private void RbtnQuality_Click(object sender, EventArgs e)
        {
          
        }

        private void rbnBtnStnInwardInspection_Click(object sender, EventArgs e)
        {
            FrmStockTransferInsp STInspection = new FrmStockTransferInsp();
            splitContainer1.Panel2.Controls.Clear();
            STInspection.TopLevel = false;
            STInspection.Parent = this.splitContainer1.Panel2;
            STInspection.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(STInspection);
            STInspection.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(STInspection.Width)) / 2), 0);
            STInspection.WindowState = FormWindowState.Normal;
            STInspection.StartPosition = FormStartPosition.CenterParent;
            STInspection.Show();
            STInspection.BringToFront();
        }

        private void rbtnPredeliveryinsp_Click(object sender, EventArgs e)
        {
           
            DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Preinsp"]) == "After")
                    {
                        FrmPreDispatchInspection PreDispatchInspection = new FrmPreDispatchInspection();
                        splitContainer1.Panel2.Controls.Clear();
                        PreDispatchInspection.TopLevel = false;
                        PreDispatchInspection.Parent = this.splitContainer1.Panel2;
                        PreDispatchInspection.Dock = DockStyle.None;
                        splitContainer1.Panel2.Controls.Add(PreDispatchInspection);
                        PreDispatchInspection.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PreDispatchInspection.Width)) / 2), 0);
                        PreDispatchInspection.WindowState = FormWindowState.Normal;
                        PreDispatchInspection.StartPosition = FormStartPosition.CenterParent;
                        PreDispatchInspection.Show();
                        PreDispatchInspection.BringToFront();
                    }
                    else if (Convert.ToString(DS.Tables[0].Rows[0]["Preinsp"]) == "Before")
                    {
                        FrmPreDeliveryInsp CustComplaintRep = new FrmPreDeliveryInsp();
                        splitContainer1.Panel2.Controls.Clear();
                        CustComplaintRep.TopLevel = false;
                        CustComplaintRep.Parent = this.splitContainer1.Panel2;
                        CustComplaintRep.Dock = DockStyle.None;
                        splitContainer1.Panel2.Controls.Add(CustComplaintRep);
                        CustComplaintRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustComplaintRep.Width)) / 2), 0);
                        CustComplaintRep.WindowState = FormWindowState.Normal;
                        CustComplaintRep.StartPosition = FormStartPosition.CenterParent;
                        CustComplaintRep.Show();
                        CustComplaintRep.BringToFront();
                        
                    }
             }
             else
             {
                 FrmPreDispatchInspection PreDispatchInspection = new FrmPreDispatchInspection();
                 splitContainer1.Panel2.Controls.Clear();
                 PreDispatchInspection.TopLevel = false;
                 PreDispatchInspection.Parent = this.splitContainer1.Panel2;
                 PreDispatchInspection.Dock = DockStyle.None;
                 splitContainer1.Panel2.Controls.Add(PreDispatchInspection);
                 PreDispatchInspection.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PreDispatchInspection.Width)) / 2), 0);
                 PreDispatchInspection.WindowState = FormWindowState.Normal;
                 PreDispatchInspection.StartPosition = FormStartPosition.CenterParent;
                 PreDispatchInspection.Show();
                 PreDispatchInspection.BringToFront();
             }
        }

        private void rbtnreinsprpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtSupplierInspectionReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtInspectionPendingReport_Click(object sender, EventArgs e)
        {
            
        }

        private void splitContainer1_Panel2_Click(object sender, EventArgs e)
        {

        }

        private void RbtRetInsReport_Click(object sender, EventArgs e)
        {
           
        }

        private void rbtnbtnSCIns_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtQSummaryReport_Click(object sender, EventArgs e)
        {
            FrmSummaryRpts ScInspRpt = new FrmSummaryRpts();
            splitContainer1.Panel2.Controls.Clear();
            ScInspRpt.TopLevel = false;
            ScInspRpt.Parent = this.splitContainer1.Panel2;
            ScInspRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScInspRpt);
            ScInspRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScInspRpt.Width)) / 2), 0);
            ScInspRpt.WindowState = FormWindowState.Normal;
            ScInspRpt.StartPosition = FormStartPosition.CenterParent;
            ScInspRpt.Show();
            ScInspRpt.BringToFront();     
        }

        private void RbnMatRetInspSummary_Click(object sender, EventArgs e)
        {
            FrmMatRetInsSum MatRetInsSum = new FrmMatRetInsSum();
            splitContainer1.Panel2.Controls.Clear();
            MatRetInsSum.TopLevel = false;
            MatRetInsSum.Parent = this.splitContainer1.Panel2;
            MatRetInsSum.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatRetInsSum);
            MatRetInsSum.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatRetInsSum.Width)) / 2), 0);
            MatRetInsSum.WindowState = FormWindowState.Normal;
            MatRetInsSum.StartPosition = FormStartPosition.CenterParent;
            MatRetInsSum.Show();
            MatRetInsSum.BringToFront();

        }

        private void RbnSuppRecInsp_Click(object sender, EventArgs e)
        {
            FrmCustInsp CustInsp = new FrmCustInsp();
            splitContainer1.Panel2.Controls.Clear();
            CustInsp.TopLevel = false;
            CustInsp.Parent = this.splitContainer1.Panel2;
            CustInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustInsp);
            CustInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustInsp.Width)) / 2), 0);
            CustInsp.WindowState = FormWindowState.Normal;
            CustInsp.StartPosition = FormStartPosition.CenterParent;
            CustInsp.Show();
            CustInsp.BringToFront();
        }

        private void RbnReceivingInspection_Click(object sender, EventArgs e)
        {
            MdlAuto.StrSelectedTab = 0;
            FrmRecInsp ReceiveInsp = new FrmRecInsp();
            splitContainer1.Panel2.Controls.Clear();
            ReceiveInsp.TopLevel = false;
            ReceiveInsp.Parent = this.splitContainer1.Panel2;
            ReceiveInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ReceiveInsp);
            ReceiveInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ReceiveInsp.Width)) / 2), 0);
            ReceiveInsp.WindowState = FormWindowState.Normal;
            ReceiveInsp.StartPosition = FormStartPosition.CenterParent;
            ReceiveInsp.Show();
            ReceiveInsp.BringToFront();
        }

        private void RbnSubcontractorInspection_Click(object sender, EventArgs e)
        {
            FrmSCInsp ScInsp = new FrmSCInsp();
            splitContainer1.Panel2.Controls.Clear();
            ScInsp.TopLevel = false;
            ScInsp.Parent = this.splitContainer1.Panel2;
            ScInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScInsp);
            ScInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScInsp.Width)) / 2), 0);
            ScInsp.WindowState = FormWindowState.Normal;
            ScInsp.StartPosition = FormStartPosition.CenterParent;
            ScInsp.Show();
            ScInsp.BringToFront();
        }

        private void RbnFinalInspection_Click(object sender, EventArgs e)
        {
            FrmFinalInsp FinalInsp = new FrmFinalInsp();
            splitContainer1.Panel2.Controls.Clear();
            FinalInsp.TopLevel = false;
            FinalInsp.Parent = this.splitContainer1.Panel2;
            FinalInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalInsp);
            FinalInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalInsp.Width)) / 2), 0);
            FinalInsp.WindowState = FormWindowState.Normal;
            FinalInsp.StartPosition = FormStartPosition.CenterParent;
            FinalInsp.Show();
            FinalInsp.BringToFront();
        }

        private void RbtnBtnInProcess_Click(object sender, EventArgs e)
        {
            FrmInpInsp InprocessInsp = new FrmInpInsp();
            splitContainer1.Panel2.Controls.Clear();
            InprocessInsp.TopLevel = false;
            InprocessInsp.Parent = this.splitContainer1.Panel2;
            InprocessInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InprocessInsp);
            InprocessInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InprocessInsp.Width)) / 2), 0);
            InprocessInsp.WindowState = FormWindowState.Normal;
            InprocessInsp.StartPosition = FormStartPosition.CenterParent;
            InprocessInsp.Show();
            InprocessInsp.BringToFront();

        }

        private void RbtnBtnMatRetInsp_Click(object sender, EventArgs e)
        {
            FrmMatReturnInspection MatRetInsp = new FrmMatReturnInspection();
            splitContainer1.Panel2.Controls.Clear();
            MatRetInsp.TopLevel = false;
            MatRetInsp.Parent = this.splitContainer1.Panel2;
            MatRetInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatRetInsp);
            MatRetInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatRetInsp.Width)) / 2), 0);
            MatRetInsp.WindowState = FormWindowState.Normal;
            MatRetInsp.StartPosition = FormStartPosition.CenterParent;
            MatRetInsp.Show();
            MatRetInsp.BringToFront();
        }

        private void rbnSalesRetInsp_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmSalesReturnInsp SalRetInsp = new FrmSalesReturnInsp();
            splitContainer1.Panel2.Controls.Clear();
            SalRetInsp.TopLevel = false;
            SalRetInsp.Parent = this.splitContainer1.Panel2;
            SalRetInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalRetInsp);
            SalRetInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalRetInsp.Width)) / 2), 0);
            SalRetInsp.WindowState = FormWindowState.Normal;
            SalRetInsp.StartPosition = FormStartPosition.CenterParent;
            SalRetInsp.Show();
            SalRetInsp.BringToFront();
        }

        private void RbtnCustomerInspection_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnCustomerInspectionReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnCustomerInspectinReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnSupplier_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SupRejQty", "TBL_SUPPINSPHD", "Reports\\SupplierRejQty.rpt", "InspNo", "Inspection No", "Reports\\SupplierRejQty.rpt", "InspDt", "", 0, "InspectionDate", 0, 0, 0, "", "", "", "", 0, "Supplier Rejected Quanlity", 1);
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

        private void RbtnSubContractor_Click_1(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SCRejQty", "Tbl_SCInspHD", "Reports\\SCRejQty.rpt", "InspNo", "Inspection No", "Reports\\SCRejQty.rpt", "InspDt", "", 0, "InspectionDate", 0, 0, 0, "", "", "", "", 0, "SubContractor Rejected Quanlity", 1);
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

        private void RbtnQuality_Click_1(object sender, EventArgs e)
        {
            FrmQualitySummaryRpt QualitySummaryRpt = new FrmQualitySummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            QualitySummaryRpt.TopLevel = false;
            QualitySummaryRpt.Parent = this.splitContainer1.Panel2;
            QualitySummaryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QualitySummaryRpt);
            QualitySummaryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QualitySummaryRpt.Width)) / 2), 0);
            QualitySummaryRpt.WindowState = FormWindowState.Normal;
            QualitySummaryRpt.Show();
            QualitySummaryRpt.BringToFront();
        }

        private void RbtnCalibrationReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            CaliEntryReport CaliReport = new CaliEntryReport();
            splitContainer1.Panel2.Controls.Clear();
            CaliReport.TopLevel = false;
            CaliReport.Parent = this.splitContainer1.Panel2;
            CaliReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CaliReport);
            CaliReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CaliReport.Width)) / 2), 0);
            CaliReport.WindowState = FormWindowState.Normal;
            CaliReport.StartPosition = FormStartPosition.CenterParent;
            CaliReport.Show();
            CaliReport.BringToFront();
        }

        private void RbtnPPM_Click_1(object sender, EventArgs e)
        {
            FrmInspectionPPM InspPPM = new FrmInspectionPPM();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InspPPM.TopLevel = false;
            InspPPM.Parent = this.splitContainer1.Panel2;
            InspPPM.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InspPPM);
            InspPPM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InspPPM.Width)) / 2), 0);
            InspPPM.WindowState = FormWindowState.Normal;
            InspPPM.Show();
            InspPPM.BringToFront();
        }

        private void RbtnScrapReport_Click_1(object sender, EventArgs e)
        {
            ScrapReport Scrap = new ScrapReport();
            splitContainer1.Panel2.Controls.Clear();
            Scrap.TopLevel = false;
            Scrap.Parent = this.splitContainer1.Panel2;
            Scrap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Scrap);
            Scrap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Scrap.Width)) / 2), 0);
            Scrap.WindowState = FormWindowState.Normal;
            Scrap.StartPosition = FormStartPosition.CenterParent;
            Scrap.Show();
            Scrap.BringToFront();
        }

        private void rbnbtnQualityRating_Click_1(object sender, EventArgs e)
        {
            FrmQualityratingforVendor Qualityrating = new FrmQualityratingforVendor();
            splitContainer1.Panel2.Controls.Clear();
            Qualityrating.TopLevel = false;
            Qualityrating.Parent = this.splitContainer1.Panel2;
            Qualityrating.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Qualityrating);
            Qualityrating.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Qualityrating.Width)) / 2), 0);
            Qualityrating.WindowState = FormWindowState.Normal;
            Qualityrating.StartPosition = FormStartPosition.CenterParent;
            Qualityrating.Show();
            Qualityrating.BringToFront();
        }

        private void RbtnFinalInspReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("FinalInspection", "Tbl_FinalInspHd", "Reports\\FinalInsp.rpt", "InspNo", "Inspection No", "Reports\\FinalInsp.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Inspection", 1);
            ReportAssign("FinalInspection", "Tbl_FinalInspHd", "Reports\\FinalInsp.rpt", "InspNo", "Inspection No", "Reports\\FinalInsp.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Inspection", 1);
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

        private void RbtnInProcessInspection_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("InprocessReport", "Tbl_InpInspHd", "Reports\\InprocessInspectionRpt.rpt", "InspectionNo", "Inspection No", "Reports\\InprocessInspectionRpt.rpt", "InspectDate", "", 0, "InspectionDate", 0, 0, 0, "", "", "", "", 0, "InProcess Inspection", 1);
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

        private void rbtnreinsprpt_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PredisInspection", "Tbl_PredisInspHd", "Reports\\PredispatchInsp.rpt", "InvoiceNo", "Invoice No", "Reports\\PredispatchInsp.rpt", "InvoiceDate", "Invoice Date", 0, "InvoiceDate", 0, 0, 0, "PartCode", "Part Code", "", "", 0, "Pre Dispatch Inspection", 1);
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

        private void RbtnCustomerInspectinReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustInspection", "Tbl_CustInspHd", "Reports\\CustInspection.rpt", "InspNo", "Inspection No", "Reports\\CustInspection.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "Custcode", "Customer Code", "ItemCode", "Item Code", 0, "Customer Inspection", 1);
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

        private void RbtSupplierInspectionReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Inspection", "TBL_SUPPINSPHD", "Reports\\SuppInspectionNew.rpt", "InspNo", "Inspection No", "Reports\\SuppInspectionNew.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "SuppCode", "Supplier Code", "ItemCode", "Item Code", 0, "Supplier Inspection", 1);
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

        private void RbtRetInsReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MaterialReturnInsp", "Tbl_MatReturnInspHd", "Reports\\MaterialReturnInsp.rpt", "InspectionNo", "Inspection No", "Reports\\MaterialReturnInsp.rpt", "InspectionDt", "", 0, "InspectionDate", 0, 0, 0, "", "", "", "", 0, "Material Return Inspection", 0);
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

        private void rbtnbtnSCIns_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SCInspection", "Tbl_SCInspHD", "Reports\\SubConInspectionnew.rpt", "InspNo", "Inspection No", "Reports\\SubConInspectionnew.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "SCName", "Subcontractor Name", "ProdName", "Item Name", 0, "Subcontractor Inspection", 1);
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

        private void RbtInspectionPendingReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SuppInspPnd", "VIWSUPPGRNPND", "Reports\\SupInspPnd.rpt", "LocationCode", "Location Code", "Reports\\SupInspPnd.rpt", "", "", 0, "", 0, 1, 0, "SupplierCode", "Supplier Code", "", "", 0, "Supplier Inspection Pending", 1);
            Report.MdiParent = this;
            Report.TopLevel = false;
            Report.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Report);
            Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            Report.WindowState = FormWindowState.Normal;
            Report.Show();
            Report.BringToFront();
            Report.FormActivated();
        }

        private void rbnbtnInspending_Click_1(object sender, EventArgs e)
        {
            FrmInsPending InsPending = new FrmInsPending(); ;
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

        private void splitContainer1_Panel2_Paint(object sender, PaintEventArgs e)
        {

        }

 
        private void RbtnCustomizedReport_Click(object sender, EventArgs e)
        {
            FrmQualityCustomizedReporttMDI InvoiceItemGraph = new FrmQualityCustomizedReporttMDI();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnQualityRating_Click(object sender, EventArgs e)
        {

            FrmQualityRatingReport InsPending = new FrmQualityRatingReport(); 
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

        private void RbtnFlashNew_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("FlashReportNew", "Tbl_FlashSuppRptHd", "Reports\\FlashReportNew.rpt", "FlashNo", "Flash No", "Reports\\FlashReportNew.rpt", "FlashDt", "Flash Dt", 0, "FlashDt", 0, 0, 0, "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", 0, "Flash", 1);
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

        private void RbtnFinalInspReportMBE_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("FinalInspection(MB)", "Tbl_FinalInspHd", "Reports\\FinalInspMB.rpt", "InspNo", "Inspection No", "Reports\\FinalInspMB.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Inspection(MB)", 1);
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

        private void RbtnRwMatInsp_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RawMaterialInsp(TestReport)", "Tbl_SuppInspHD", "Reports\\TestReport(SuppInsp).rpt", "InspNo", "Inspection No", "Reports\\TestReport(SuppInsp).rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "RawMaterialInsp(TestReport)", 1);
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

        private void RbtnRawMatInspLC_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RawMaterialInsp(TestReport)-2", "Tbl_SuppInspHD", "Reports\\TestReport(SuppInsp)-2.rpt", "InspNo", "Inspection No", "Reports\\TestReport(SuppInsp)-2.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "RawMaterialInsp(TestReport)-2", 1);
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

        private void RbtnRwMatInsS9_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RawMaterialInsp(TestReport)-3", "Tbl_SuppInspHD", "Reports\\TestReport(SuppInsp)-S9.rpt", "InspNo", "Inspection No", "Reports\\TestReport(SuppInsp)-S9.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "RawMaterialInsp(TestReport)-2", 1);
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

        private void RbtnMatAna_Click(object sender, EventArgs e)
        {

            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("MB FinalReport", "Tbl_FinalInspHd", "Reports\\MBFinalReport.rpt", "InspNo", "Inspection No", "Reports\\MBFinalReport.rpt", "InspDt", "Inspection Date", 0, "InspDt", 0, 0, 0, "PartNo", "Item Code", "", "", 0, "Final Dimension", 1);
            ////ReportAssign("MB FinalReport", "Tbl_FinalInspHd", "Reports\\MBFinalReport.rpt", "", "", "Reports\\MBFinalReport.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Material Analysis Report", 1);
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

        private void RbtnReport_Click(object sender, EventArgs e)
        {
            FrmBellowsReport InsPending = new FrmBellowsReport(); ;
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

        private void RbtnFrmCustomerComplaint_Click(object sender, EventArgs e)
        {
            FrmCustomerComplaint CustomerComplaint = new FrmCustomerComplaint();
            splitContainer1.Panel2.Controls.Clear();
            CustomerComplaint.TopLevel = false;
            CustomerComplaint.Parent = this.splitContainer1.Panel2;
            CustomerComplaint.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerComplaint);
            CustomerComplaint.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerComplaint.Width)) / 2), 0);
            CustomerComplaint.WindowState = FormWindowState.Normal;
            CustomerComplaint.StartPosition = FormStartPosition.CenterParent;
            CustomerComplaint.Show();
            CustomerComplaint.BringToFront();

        }

        private void RbtnFrmCustomerComplaintApproval_Click(object sender, EventArgs e)
        {
            FrmCustomerComplaintApproval CustomerComplaintApproval = new FrmCustomerComplaintApproval();
            splitContainer1.Panel2.Controls.Clear();
            CustomerComplaintApproval.TopLevel = false;
            CustomerComplaintApproval.Parent = this.splitContainer1.Panel2;
            CustomerComplaintApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerComplaintApproval);
            CustomerComplaintApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerComplaintApproval.Width)) / 2), 0);
            CustomerComplaintApproval.WindowState = FormWindowState.Normal;
            CustomerComplaintApproval.StartPosition = FormStartPosition.CenterParent;
            CustomerComplaintApproval.Show();
            CustomerComplaintApproval.BringToFront();
        }

        private void RbtnCustCompRep_Click(object sender, EventArgs e)
        {
            CustCompRep CustComplaintRep = new CustCompRep();
            splitContainer1.Panel2.Controls.Clear();
            CustComplaintRep.TopLevel = false;
            CustComplaintRep.Parent = this.splitContainer1.Panel2;
            CustComplaintRep.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustComplaintRep);
            CustComplaintRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustComplaintRep.Width)) / 2), 0);
            CustComplaintRep.WindowState = FormWindowState.Normal;
            CustComplaintRep.StartPosition = FormStartPosition.CenterParent;
            CustComplaintRep.Show();
            CustComplaintRep.BringToFront();
        }

        private void Rbn_FinalProductRequstion_Click(object sender, EventArgs e)
        {
             //String itemdetails = SW.SWGet_Name("FinalProductRequsition", "Tbl_QualitySettingScreen", "FinalProductRequsition", "YES");
             //if (itemdetails == "YES")
             //{
             //    Rbn_FinalProductRequstion.Visible = true;
             //    SW.SetFunctionalrights("Quality", "Final Product Requisition");
             //    FrmFianlProductRequstion FianlProductRequstion = new FrmFianlProductRequstion();
             //    splitContainer1.Panel2.Controls.Clear();
             //    FianlProductRequstion.TopLevel = false;
             //    FianlProductRequstion.Parent = this.splitContainer1.Panel2;
             //    FianlProductRequstion.Dock = DockStyle.None;
             //    splitContainer1.Panel2.Controls.Add(FianlProductRequstion);
             //    FianlProductRequstion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FianlProductRequstion.Width)) / 2), 0);
             //    FianlProductRequstion.WindowState = FormWindowState.Normal;
             //    FianlProductRequstion.StartPosition = FormStartPosition.CenterParent;
             //    FianlProductRequstion.Show();
             //    FianlProductRequstion.BringToFront();
             //}
             //else
             //{
             //    Rbn_FinalProductRequstion.Visible = false;
             //}
        }

        private void RbtnFinalProductRequestReport_Click(object sender, EventArgs e)
        {
            //FrmFinalProductReqestionReport FinalProductReqestionReport = new FrmFinalProductReqestionReport();
            //splitContainer1.Panel2.Controls.Clear();
            //FinalProductReqestionReport.TopLevel = false;
            //FinalProductReqestionReport.Parent = this.splitContainer1.Panel2;
            //FinalProductReqestionReport.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(FinalProductReqestionReport);
            //FinalProductReqestionReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalProductReqestionReport.Width)) / 2), 0);
            //FinalProductReqestionReport.WindowState = FormWindowState.Normal;
            //FinalProductReqestionReport.StartPosition = FormStartPosition.CenterParent;
            //FinalProductReqestionReport.Show();
            //FinalProductReqestionReport.BringToFront();
        }

        private void RbtnPDIReport_Click(object sender, EventArgs e)
        {
            FrmPDISummaryReport FinalProductReqestionReport = new FrmPDISummaryReport();
            splitContainer1.Panel2.Controls.Clear();
            FinalProductReqestionReport.TopLevel = false;
            FinalProductReqestionReport.Parent = this.splitContainer1.Panel2;
            FinalProductReqestionReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalProductReqestionReport);
            FinalProductReqestionReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalProductReqestionReport.Width)) / 2), 0);
            FinalProductReqestionReport.WindowState = FormWindowState.Normal;
            FinalProductReqestionReport.StartPosition = FormStartPosition.CenterParent;
            FinalProductReqestionReport.Show();
            FinalProductReqestionReport.BringToFront();
        }

        private void RbtnRejectionAndReworkSummaryReport_Click(object sender, EventArgs e)
        {
            FrmRejectionNewAnalysis FinalProductReqestionReport = new FrmRejectionNewAnalysis();
            splitContainer1.Panel2.Controls.Clear();
            FinalProductReqestionReport.TopLevel = false;
            FinalProductReqestionReport.Parent = this.splitContainer1.Panel2;
            FinalProductReqestionReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalProductReqestionReport);
            FinalProductReqestionReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalProductReqestionReport.Width)) / 2), 0);
            FinalProductReqestionReport.WindowState = FormWindowState.Normal;
            FinalProductReqestionReport.StartPosition = FormStartPosition.CenterParent;
            FinalProductReqestionReport.Show();
            FinalProductReqestionReport.BringToFront();
        }

        private void RbtnFormReworkitemapping_Click(object sender, EventArgs e)
        {

            ControlsMin();
            FrmReworkItemMap Rework = new FrmReworkItemMap();

            splitContainer1.Panel2.Controls.Clear();
            Rework.TopLevel = false;
            Rework.Parent = this.splitContainer1.Panel2;
            Rework.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Rework);
            Rework.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Rework.Width)) / 2), 0);
            Rework.WindowState = FormWindowState.Normal;
            Rework.StartPosition = FormStartPosition.CenterParent;
            Rework.Show();
            Rework.BringToFront();

      }

        private void RbtnCaliEntry_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CaliEntry", "Tbl_CaliEntry", "Reports//CaliEntry.rpt", "LocationCode", "Location Code", "Reports//CaliEntry.rpt", "", "", 0, "EntDate", 0, 1, 0, "EntryNo", "Entry No", "", "", 0, "Calibaration Entry", 1);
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

        private void RbnInspection_Click(object sender, EventArgs e)
        {
            FrmInpInsp InprocessInsp = new FrmInpInsp();
            splitContainer1.Panel2.Controls.Clear();
            InprocessInsp.TopLevel = false;
            InprocessInsp.Parent = this.splitContainer1.Panel2;
            InprocessInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InprocessInsp);
            InprocessInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InprocessInsp.Width)) / 2), 0);
            InprocessInsp.WindowState = FormWindowState.Normal;
            InprocessInsp.StartPosition = FormStartPosition.CenterParent;
            InprocessInsp.Show();
            InprocessInsp.BringToFront();
        }

      
    }
}
