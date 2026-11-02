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
    public partial class frmProductionMDInew : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
       
    
        //**//Transaction Screens//**//
        FrmRepNew    RepNew = new FrmRepNew();
        FrmRepNew Repnew = new FrmRepNew();

       // frmFlowProcess FlowProcess = new frmFlowProcess();
    
        FrmReport Report = new FrmReport();
       
        frmMCSprint MscPrint = new frmMCSprint();
        

        
     
        //private int childFormNumber = 0;

        public frmProductionMDInew()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
            RepNew.Hide();
                  
            MscPrint.Hide();
        
           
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
                for (int i = 0; i <= RbnOrderProcess.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnOrderProcess.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton)) 
                        {
                            try
                            {
                                string name = RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnOrderProcess.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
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

        private void frmProductionMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Production -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = RbnOrderProcess.Height;
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
            MdlAuto.ModuleName = "Production";
        }

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnOrderProcess.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnOrderProcess.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = false;
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RBtnJobCardReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnScreenPrintReport);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSummaryReport);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnMasterReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnMasterReport);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbnProductionEntry")
                        {
                            SW.SplitbuttonVisibleFalse(RbnProductionEntry);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnPendingReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnPendingReport);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton4")
                        {
                            SW.SplitbuttonVisibleFalse(ribbonSplitButton4);
                        }
                        
                        
                      
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Production", "");
            for (int i = 0; i <= RbnOrderProcess.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnOrderProcess.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnOrderProcess.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnScreenPrintReport, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummaryReport, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnMasterReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMasterReport, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbnProductionEntry")
                        {
                            SW.SplitbuttonVisibleTrue(RbnProductionEntry, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton1, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton2")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton2, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnMachine")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMachine, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnPendingReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnPendingReport, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton4")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton4, Dt);
                        }
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }
        }

        private void frmProductionMDInew_FormClosing(object sender, FormClosingEventArgs e)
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

        private void tbtnOperation_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "Production";
            FrmOperation Operation = new FrmOperation();
            splitContainer1.Panel2.Controls.Clear();
            Operation.TopLevel = false;
            Operation.Parent = this.splitContainer1.Panel2;
            Operation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Operation);
            Operation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Operation.Width)) / 2), 0);
            Operation.WindowState = FormWindowState.Normal;
            Operation.StartPosition = FormStartPosition.CenterParent;
            Operation.Show();
            Operation.BringToFront();
        }

        private void RbtnFlowProcess_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "Production";
            MdlAuto.BomApprove = 0;
            frmFlowProcess FlowProcess = new frmFlowProcess();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FlowProcess.TopLevel = false;
            FlowProcess.Parent = this.splitContainer1.Panel2;
            FlowProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FlowProcess);
            FlowProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FlowProcess.Width)) / 2), 0);
            FlowProcess.WindowState = FormWindowState.Normal;
            FlowProcess.StartPosition = FormStartPosition.CenterParent;
            FlowProcess.Show();
            FlowProcess.BringToFront();
        }

        private void RbtnBOM_Click(object sender, EventArgs e)
        {
            DataSet DS = new DataSet();
            DS = BL.Productionsettingscreenselectdt("SelectDt", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["BomType"]) == "Plastic")
                {

                    MdlAuto.ModuleName = "Production";
                    FrmBom1 BOM = new FrmBom1();
                    splitContainer1.Panel2.Controls.Clear();
                    BOM.TopLevel = false;
                    BOM.Parent = this.splitContainer1.Panel2;
                    BOM.Dock = DockStyle.None;
                    splitContainer1.Panel2.Controls.Add(BOM);
                    BOM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BOM.Width)) / 2), 0);
                    BOM.WindowState = FormWindowState.Normal;
                    BOM.StartPosition = FormStartPosition.CenterParent;
                    BOM.Show();
                    BOM.BringToFront();
                }
                else
                {
                    MdlAuto.ModuleName = "Production";
                    FrmBom BOM = new FrmBom();
                    splitContainer1.Panel2.Controls.Clear();
                    BOM.TopLevel = false;
                    BOM.Parent = this.splitContainer1.Panel2;
                    BOM.Dock = DockStyle.None;
                    splitContainer1.Panel2.Controls.Add(BOM);
                    BOM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BOM.Width)) / 2), 0);
                    BOM.WindowState = FormWindowState.Normal;
                    BOM.StartPosition = FormStartPosition.CenterParent;
                    BOM.Show();
                    BOM.BringToFront();
                }
            }
            else
            {
                MdlAuto.BomApprove = 0;
                MdlAuto.ModuleName = "Production";
                FrmBom BOM = new FrmBom();
                splitContainer1.Panel2.Controls.Clear();
                BOM.TopLevel = false;
                BOM.Parent = this.splitContainer1.Panel2;
                BOM.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(BOM);
                BOM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BOM.Width)) / 2), 0);
                BOM.WindowState = FormWindowState.Normal;
                BOM.StartPosition = FormStartPosition.CenterParent;
                BOM.Show();
                BOM.BringToFront();
            }

        
        }

        private void RbtnBOMApproval_Click(object sender, EventArgs e)
        {
            //if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SARAN" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "MOHAN")
            //{

                FrmBOMApproval BOMApprove = new FrmBOMApproval();
                splitContainer1.Panel2.Controls.Clear();
                BOMApprove.TopLevel = false;
                BOMApprove.Parent = this.splitContainer1.Panel2;
                BOMApprove.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(BOMApprove);
                BOMApprove.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BOMApprove.Width)) / 2), 0);
                BOMApprove.WindowState = FormWindowState.Normal;
                BOMApprove.StartPosition = FormStartPosition.CenterParent;
                BOMApprove.Show();
                BOMApprove.BringToFront();
            //}
        }

        private void RbtnMachineCategory_Click(object sender, EventArgs e)
        {
            FrmMacCategory MachineCat = new FrmMacCategory();
            splitContainer1.Panel2.Controls.Clear();
            MachineCat.TopLevel = false;
            MachineCat.Parent = this.splitContainer1.Panel2;
            MachineCat.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MachineCat);
            MachineCat.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MachineCat.Width)) / 2), 0);
            MachineCat.WindowState = FormWindowState.Normal;
            MachineCat.StartPosition = FormStartPosition.CenterParent;
            MachineCat.Show();
            MachineCat.BringToFront();
        }

        private void RbtnMachineDetails_Click(object sender, EventArgs e)
        {
            FrmMachine Machine = new FrmMachine();
            splitContainer1.Panel2.Controls.Clear();
            Machine.TopLevel = false;
            Machine.Parent = this.splitContainer1.Panel2;
            Machine.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Machine);
            Machine.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Machine.Width)) / 2), 0);
            Machine.WindowState = FormWindowState.Normal;
            Machine.StartPosition = FormStartPosition.CenterParent;
            Machine.Show();
            Machine.BringToFront();
        }

        private void RbtnMouldDetails_Click(object sender, EventArgs e)
        {
            FrmMould Mould = new FrmMould();
            MdlAuto.ModuleName = "Production";
          
            splitContainer1.Panel2.Controls.Clear();
            Mould.TopLevel = false;
            Mould.Parent = this.splitContainer1.Panel2;
            Mould.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Mould);
            Mould.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Mould.Width)) / 2), 0);
            Mould.WindowState = FormWindowState.Normal;
            Mould.StartPosition = FormStartPosition.CenterParent;
            Mould.Show();
            Mould.BringToFront();
        }

        private void RbtnProductionSchedule_Click(object sender, EventArgs e)
        {
            FrmJobOrder JobOrderDetails = new FrmJobOrder();
            splitContainer1.Panel2.Controls.Clear();
            JobOrderDetails.TopLevel = false;
            JobOrderDetails.Parent = this.splitContainer1.Panel2;
            JobOrderDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobOrderDetails);
            JobOrderDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobOrderDetails.Width)) / 2), 0);
            JobOrderDetails.WindowState = FormWindowState.Normal;
            JobOrderDetails.StartPosition = FormStartPosition.CenterParent;
            JobOrderDetails.Show();
            JobOrderDetails.BringToFront();
        }

        private void RbtnJobCard_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnJobInitiation_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnMaterialRequest_Click(object sender, EventArgs e)
        {
        }

        private void RbtnGeneralRequest_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnProductionEntry_Click(object sender, EventArgs e)
        {
            //FrmPrdEnt ProdEntry = new FrmPrdEnt();
            //splitContainer1.Panel2.Controls.Clear();
            //ProdEntry.TopLevel = false;
            //ProdEntry.Parent = this.splitContainer1.Panel2;
            //ProdEntry.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(ProdEntry);
            //ProdEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdEntry.Width)) / 2), 0);
            //ProdEntry.WindowState = FormWindowState.Normal;
            //ProdEntry.StartPosition = FormStartPosition.CenterParent;
            //ProdEntry.Show();
            //ProdEntry.BringToFront();
        }

        private void RbtnMaterialReturn_Click(object sender, EventArgs e)
        {
            FrmMatReturn MatRet = new FrmMatReturn();
            splitContainer1.Panel2.Controls.Clear();
            MatRet.TopLevel = false;
            MatRet.Parent = this.splitContainer1.Panel2;
            MatRet.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatRet);
            MatRet.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatRet.Width)) / 2), 0);
            MatRet.WindowState = FormWindowState.Normal;
            MatRet.StartPosition = FormStartPosition.CenterParent;
            MatRet.Show();
            MatRet.BringToFront();
        }

        private void RbtnBOMReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnStickerConfig_Click(object sender, EventArgs e)
        {
            FrmStickerConfig StickConfig = new FrmStickerConfig();
            splitContainer1.Panel2.Controls.Clear();
            StickConfig.TopLevel = false;
            StickConfig.Parent = this.splitContainer1.Panel2;
            StickConfig.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StickConfig);
            StickConfig.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StickConfig.Width)) / 2), 0);
            StickConfig.WindowState = FormWindowState.Normal;
            StickConfig.StartPosition = FormStartPosition.CenterParent;
            StickConfig.Show();
            StickConfig.BringToFront();
        }

        private void RbtnStickerPrint_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MscPrint.TopLevel = false;
            MscPrint.Parent = this.splitContainer1.Panel2;
            MscPrint.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MscPrint);
            MscPrint.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MscPrint.Width)) / 2), 0);
            MscPrint.WindowState = FormWindowState.Normal;
            MscPrint.StartPosition = FormStartPosition.CenterParent;
            MscPrint.Show();
            MscPrint.BringToFront();
        }

        private void RbtnBOMDetails_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnReturnToStore_Click(object sender, EventArgs e)
        {
            FrmReturnToStore Rts = new FrmReturnToStore();
            splitContainer1.Panel2.Controls.Clear();
            Rts.TopLevel = false;
            Rts.Parent = this.splitContainer1.Panel2;
            Rts.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Rts);
            Rts.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Rts.Width)) / 2), 0);
            Rts.WindowState = FormWindowState.Normal;
            Rts.StartPosition = FormStartPosition.CenterParent;
            Rts.Show();
            Rts.BringToFront();

        }

        private void RbtnPrdSumReport_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PrdEntSum","ViwProdSummary","Reports\\PrdEntPart.rpt","PartNo","Product Code","Reports\\PrdEntPart.rpt", "ProductionDate", "", 0, "ProductionDate", 0, 0, 0, "", "", "", "", 0, "Production Entry", 1);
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

        private void RbnBtnMaterialRequest_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("MatReq", "Tbl_MatReqHd", "Reports\\MaterialRequest.rpt", "LocationCode", "Location Code", "Reports\\MaterialRequest.rpt", "", "", 0, "", 0, 1, 0, "ReqNo", "Request No", "", "", 0, "Material Request", 0);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
            //RepNew.OptAll.Visible = false;
        }

        private void RbnBtnRequestVsissue_Click(object sender, EventArgs e)
        {

            //FrmMatReqVsIssue MatReqVsIssue = new FrmMatReqVsIssue();
            //splitContainer1.Panel2.Controls.Clear();
            //MatReqVsIssue.TopLevel = false;
            //MatReqVsIssue.Parent = this.splitContainer1.Panel2;
            //MatReqVsIssue.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(MatReqVsIssue);
            //MatReqVsIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatReqVsIssue.Width)) / 2), 0);
            //MatReqVsIssue.WindowState = FormWindowState.Normal;
            //MatReqVsIssue.StartPosition = FormStartPosition.CenterParent;
            //MatReqVsIssue.Show();
            //MatReqVsIssue.BringToFront();
        }

       

        private void RbtnProdSum1_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnPrdSum2_Click(object sender, EventArgs e)
        {
            FrmPructSummRpt PrdSumReport = new FrmPructSummRpt();
            splitContainer1.Panel2.Controls.Clear();
            PrdSumReport.TopLevel = false;
            PrdSumReport.Parent = this.splitContainer1.Panel2;
            PrdSumReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PrdSumReport);
            PrdSumReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PrdSumReport.Width)) / 2), 0);
            PrdSumReport.WindowState = FormWindowState.Normal;
            PrdSumReport.StartPosition = FormStartPosition.CenterParent;
            PrdSumReport.Show();
            PrdSumReport.BringToFront();

        }

        private void rbtnJobCardDocRpt_Click(object sender, EventArgs e)
        {

           

        }

        private void rbnbtnMatRetInspSumm_Click(object sender, EventArgs e)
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

        private void rbnbtnMaterialRet_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MaterialReturn", "Tbl_MatReturnHd", "Reports\\MaterialReturn.rpt", "ReturnNo", "Return No", "Reports\\MaterialReturn.rpt", "ReturnDt", "", 0, "ReturnDate", 0, 0, 0, "", "", "", "", 0, "Material Return Details", 0);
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

        private void RbtnGenReqReport_Click(object sender, EventArgs e)
        {
        
            
        }

        private void rbnbtnProSumm_Click(object sender, EventArgs e)
        {
            FrmProdSchSum ProdSchSum = new FrmProdSchSum();
            splitContainer1.Panel2.Controls.Clear();
            ProdSchSum.TopLevel = false;
            ProdSchSum.Parent = this.splitContainer1.Panel2;
            ProdSchSum.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProdSchSum);
            ProdSchSum.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdSchSum.Width)) / 2), 0);
            ProdSchSum.WindowState = FormWindowState.Normal;
            ProdSchSum.StartPosition = FormStartPosition.CenterParent;
            ProdSchSum.Show();
            ProdSchSum.BringToFront();
        }

        private void RbtnGenIssMat_Click(object sender, EventArgs e)
        {
            
        }

        private void rbnGenMaterial_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();

            ReportAssign("GenMaterialReq", "Tbl_GenMatReqHd", "Reports\\GenMaterialRequest.rpt", "LocationCode", "Location Code", "Reports\\GenMaterialRequest.rpt", "", "", 0, "", 0, 1, 0, "RequestNo", "Request No", "", "", 0, "General Material Request Details", 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
            RepNew.OptAll.Visible = false;
        }

        private void RBtnSlNoAllocation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmJobcardTransfer JobCardTransfer = new FrmJobcardTransfer();
            splitContainer1.Panel2.Controls.Clear();
            JobCardTransfer.TopLevel = false;
            JobCardTransfer.Parent = this.splitContainer1.Panel2;
            JobCardTransfer.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobCardTransfer);
            JobCardTransfer.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobCardTransfer.Width)) / 2), 0);
            JobCardTransfer.WindowState = FormWindowState.Normal;
            JobCardTransfer.StartPosition = FormStartPosition.CenterParent;
            JobCardTransfer.Show();
            JobCardTransfer.BringToFront();
        }

        private void RbtnFlowProcessApp_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "Production";
            ControlsMin();
            FrmFlowProcessApproval ProcessApproval = new FrmFlowProcessApproval();
            splitContainer1.Panel2.Controls.Clear();
            ProcessApproval.TopLevel = false;
            ProcessApproval.Parent = this.splitContainer1.Panel2;
            ProcessApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProcessApproval);
            ProcessApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProcessApproval.Width)) / 2), 0);
            ProcessApproval.WindowState = FormWindowState.Normal;
            ProcessApproval.StartPosition = FormStartPosition.CenterParent;
            ProcessApproval.Show();
            ProcessApproval.BringToFront();
        }

        private void RbtnProdCard_Click(object sender, EventArgs e)
        {
            FrmProductionCardReport ProdCard = new FrmProductionCardReport();
            splitContainer1.Panel2.Controls.Clear();
            ProdCard.TopLevel = false;
            ProdCard.Parent = this.splitContainer1.Panel2;
            ProdCard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProdCard);
            ProdCard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdCard.Width)) / 2), 0);
            ProdCard.WindowState = FormWindowState.Normal;
            ProdCard.StartPosition = FormStartPosition.CenterParent;
            ProdCard.Show();
            ProdCard.BringToFront();
        }

        private void RbtnRetstoreRpt_Click(object sender, EventArgs e)
        {
            
           

        }

        private void rbtnSlAllocation_Click(object sender, EventArgs e)
        {
            SerialNoAllocationRpt SlAcclocationDetails = new SerialNoAllocationRpt();
            splitContainer1.Panel2.Controls.Clear();
            SlAcclocationDetails.TopLevel = false;
            SlAcclocationDetails.Parent = this.splitContainer1.Panel2;
            SlAcclocationDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SlAcclocationDetails);
            SlAcclocationDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SlAcclocationDetails.Width)) / 2), 0);
            SlAcclocationDetails.WindowState = FormWindowState.Normal;
            SlAcclocationDetails.StartPosition = FormStartPosition.CenterParent;
            SlAcclocationDetails.Show();
            SlAcclocationDetails.BringToFront();
        }

        private void RbtnShearingReq_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnShearingPdrEntry_Click(object sender, EventArgs e)
        {
            FrmShearingProdEntry ShearingPrdEntry = new FrmShearingProdEntry();
            splitContainer1.Panel2.Controls.Clear();
            ShearingPrdEntry.TopLevel = false;
            ShearingPrdEntry.Parent = this.splitContainer1.Panel2;
            ShearingPrdEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ShearingPrdEntry);
            ShearingPrdEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ShearingPrdEntry.Width)) / 2), 0);
            ShearingPrdEntry.WindowState = FormWindowState.Normal;
            ShearingPrdEntry.StartPosition = FormStartPosition.CenterParent;
            ShearingPrdEntry.Show();
            ShearingPrdEntry.BringToFront();
        }

        private void RbnJobcardPnd_Click(object sender, EventArgs e)
        {
            
        }

        private void RBtnJobcardStatus_Click(object sender, EventArgs e)
        {

            

        }

        private void RbtnProdRevReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnShearingProdSumm_Click(object sender, EventArgs e)
        {
            FrmShearingProductionRpt ShearPrdEntryRpt = new FrmShearingProductionRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ShearPrdEntryRpt.TopLevel = false;
            ShearPrdEntryRpt.Parent = this.splitContainer1.Panel2;
            ShearPrdEntryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ShearPrdEntryRpt);
            ShearPrdEntryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ShearPrdEntryRpt.Width)) / 2), 0);
            ShearPrdEntryRpt.WindowState = FormWindowState.Normal;
            ShearPrdEntryRpt.StartPosition = FormStartPosition.CenterParent;
            ShearPrdEntryRpt.Show();
            ShearPrdEntryRpt.BringToFront();
        }

        //private void RbtnToolMaster_Click(object sender, EventArgs e)
        //{
        //    FrmToolMaster Tool = new FrmToolMaster();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    Tool.TopLevel = false;
        //    Tool.Parent = this.splitContainer1.Panel2;
        //    Tool.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(Tool);
        //    Tool.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Tool.Width)) / 2), 0);
        //    Tool.WindowState = FormWindowState.Normal;
        //    Tool.StartPosition = FormStartPosition.CenterParent;
        //    Tool.Show();
        //    Tool.BringToFront(); 
        //}

        private void RbnReworkMatReq_Click(object sender, EventArgs e)
        {
             
        }

        private void ToolMaster_Click(object sender, EventArgs e)
        {
            FrmToolMaster Tool = new FrmToolMaster();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Tool.TopLevel = false;
            Tool.Parent = this.splitContainer1.Panel2;
            Tool.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Tool);
            Tool.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Tool.Width)) / 2), 0);
            Tool.WindowState = FormWindowState.Normal;
            Tool.StartPosition = FormStartPosition.CenterParent;
            Tool.Show();
            Tool.BringToFront(); 
        }

        private void ToolFamily_Click(object sender, EventArgs e)
        {
            FrmToolFamilyMaster Tool = new FrmToolFamilyMaster();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Tool.TopLevel = false;
            Tool.Parent = this.splitContainer1.Panel2;
            Tool.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Tool);
            Tool.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Tool.Width)) / 2), 0);
            Tool.WindowState = FormWindowState.Normal;
            Tool.StartPosition = FormStartPosition.CenterParent;
            Tool.Show();
            Tool.BringToFront(); 
        }

        private void RbtnODMachine_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnSharingLayout_Click(object sender, EventArgs e)
        {
            FrmShearingLayout SLayout = new FrmShearingLayout();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SLayout.TopLevel = false;
            SLayout.Parent = this.splitContainer1.Panel2;
            SLayout.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SLayout);
            SLayout.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SLayout.Width)) / 2), 0);
            SLayout.WindowState = FormWindowState.Normal;
            SLayout.StartPosition = FormStartPosition.CenterParent;
            SLayout.Show();
            SLayout.BringToFront();
        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
        //    FrmJobcardVSGRNStatus JobcardVSGRNStatus = new FrmJobcardVSGRNStatus();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    JobcardVSGRNStatus.TopLevel = false;
        //    JobcardVSGRNStatus.Parent = this.splitContainer1.Panel2;
        //    JobcardVSGRNStatus.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(JobcardVSGRNStatus);
        //    JobcardVSGRNStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobcardVSGRNStatus.Width)) / 2), 0);
        //    JobcardVSGRNStatus.WindowState = FormWindowState.Normal;
        //    JobcardVSGRNStatus.Show();
        //    JobcardVSGRNStatus.BringToFront();
          

        }

        private void ribBtnToolHistryRpt_Click(object sender, EventArgs e)
        {
            FrmToolHistroyCard ToolHistroyCard = new FrmToolHistroyCard();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolHistroyCard.TopLevel = false;
            ToolHistroyCard.Parent = this.splitContainer1.Panel2;
            ToolHistroyCard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolHistroyCard);
            ToolHistroyCard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolHistroyCard.Width)) / 2), 0);
            ToolHistroyCard.WindowState = FormWindowState.Normal;
            ToolHistroyCard.Show();
            ToolHistroyCard.BringToFront();
        }

        private void RbtnProdMasterReport_Click(object sender, EventArgs e)
        {
           
        }

        private void ribbonButton2_Click(object sender, EventArgs e)
        {
            //FrmRwPrdEnt RwPrdEnt = new FrmRwPrdEnt();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RwPrdEnt.TopLevel = false;
            //RwPrdEnt.Parent = this.splitContainer1.Panel2;
            //RwPrdEnt.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RwPrdEnt);
            //RwPrdEnt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RwPrdEnt.Width)) / 2), 0);
            //RwPrdEnt.WindowState = FormWindowState.Normal;
            //RwPrdEnt.StartPosition = FormStartPosition.CenterParent;
            //RwPrdEnt.Show();
            //RwPrdEnt.BringToFront();
        }

        private void RbtnPartconvertion_Click(object sender, EventArgs e)
        {
            FrmPartConversion PartConversion = new FrmPartConversion();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartConversion.TopLevel = false;
            PartConversion.Parent = this.splitContainer1.Panel2;
            PartConversion.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartConversion);
            PartConversion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartConversion.Width)) / 2), 0);
            PartConversion.WindowState = FormWindowState.Normal;
            PartConversion.StartPosition = FormStartPosition.CenterParent;
            PartConversion.Show();
            PartConversion.BringToFront();
        }

        private void RbtnNpdProdEntry_Click(object sender, EventArgs e)
        {
            //FrmNPDPrdEnt PartConversion = new FrmNPDPrdEnt();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //PartConversion.TopLevel = false;
            //PartConversion.Parent = this.splitContainer1.Panel2;
            //PartConversion.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(PartConversion);
            //PartConversion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartConversion.Width)) / 2), 0);
            //PartConversion.WindowState = FormWindowState.Normal;
            //PartConversion.StartPosition = FormStartPosition.CenterParent;
            //PartConversion.Show();
            //PartConversion.BringToFront();
        }

        private void RbtnNpdProdEntry_Click_1(object sender, EventArgs e)
        {
            FrmNPDPrdEnt PartConversion = new FrmNPDPrdEnt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartConversion.TopLevel = false;
            PartConversion.Parent = this.splitContainer1.Panel2;
            PartConversion.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartConversion);
            PartConversion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartConversion.Width)) / 2), 0);
            PartConversion.WindowState = FormWindowState.Normal;
            PartConversion.StartPosition = FormStartPosition.CenterParent;
            PartConversion.Show();
            PartConversion.BringToFront();
        }

      

        private void RbtnMachineCapacityplan_Click(object sender, EventArgs e)
        {

           

        }

        private void Rbtnmachineloadanalysis_Click(object sender, EventArgs e)
        {
           

        }

        private void RbtnPartVsMachineMapp_Click(object sender, EventArgs e)
        {
            FrmPartVsMachineMapping PartVsMachine = new FrmPartVsMachineMapping();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartVsMachine.TopLevel = false;
            PartVsMachine.Parent = this.splitContainer1.Panel2;
            PartVsMachine.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartVsMachine);
            PartVsMachine.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartVsMachine.Width)) / 2), 0);
            PartVsMachine.WindowState = FormWindowState.Normal;
            PartVsMachine.StartPosition = FormStartPosition.CenterParent;
            PartVsMachine.Show();
            PartVsMachine.BringToFront();
        }

        private void ribtnGeneralMatReturn_Click(object sender, EventArgs e)
        {
            FrmGeneralMatReturn PartConversion = new FrmGeneralMatReturn();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartConversion.TopLevel = false;
            PartConversion.Parent = this.splitContainer1.Panel2;
            PartConversion.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartConversion);
            PartConversion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartConversion.Width)) / 2), 0);
            PartConversion.WindowState = FormWindowState.Normal;
            PartConversion.StartPosition = FormStartPosition.CenterParent;
            PartConversion.Show();
            PartConversion.BringToFront();
        }

        private void RbtnOpWiseProd_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnODMachine_Click_1(object sender, EventArgs e)
        {
            FrmSpecialOperation ODmachining = new FrmSpecialOperation();
            splitContainer1.Panel2.Controls.Clear();
            ODmachining.TopLevel = false;
            ODmachining.Parent = this.splitContainer1.Panel2;
            ODmachining.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ODmachining);
            ODmachining.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ODmachining.Width)) / 2), 0);
            ODmachining.WindowState = FormWindowState.Normal;
            ODmachining.StartPosition = FormStartPosition.CenterParent;
            ODmachining.Show();
            ODmachining.BringToFront(); 
        }

        private void RbtnmachineCapacity_Click(object sender, EventArgs e)
        {
           
        }

        private void Rbtnmachineloadanalysis_Click_1(object sender, EventArgs e)
        {
           

        }

        private void RbtnJobCard_Click_1(object sender, EventArgs e)
        {
            FrmJobCard JobCard = new FrmJobCard();
            splitContainer1.Panel2.Controls.Clear();
            JobCard.TopLevel = false;
            JobCard.Parent = this.splitContainer1.Panel2;
            JobCard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobCard);
            JobCard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobCard.Width)) / 2), 0);
            JobCard.WindowState = FormWindowState.Normal;
            JobCard.StartPosition = FormStartPosition.CenterParent;
            JobCard.Show();
            JobCard.BringToFront();
        }

        private void RbtnJobInitiation_Click_1(object sender, EventArgs e)
        {
            FrmJobInitiationNote JobInitNote = new FrmJobInitiationNote();
            splitContainer1.Panel2.Controls.Clear();
            JobInitNote.TopLevel = false;
            JobInitNote.Parent = this.splitContainer1.Panel2;
            JobInitNote.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobInitNote);
            JobInitNote.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobInitNote.Width)) / 2), 0);
            JobInitNote.WindowState = FormWindowState.Normal;
            JobInitNote.StartPosition = FormStartPosition.CenterParent;
            JobInitNote.Show();
            JobInitNote.BringToFront();
        }

        private void RBtnJobCardTransfer_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmJobcardTransfer JobCardTransfer = new FrmJobcardTransfer();
            splitContainer1.Panel2.Controls.Clear();
            JobCardTransfer.TopLevel = false;
            JobCardTransfer.Parent = this.splitContainer1.Panel2;
            JobCardTransfer.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobCardTransfer);
            JobCardTransfer.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobCardTransfer.Width)) / 2), 0);
            JobCardTransfer.WindowState = FormWindowState.Normal;
            JobCardTransfer.StartPosition = FormStartPosition.CenterParent;
            JobCardTransfer.Show();
            JobCardTransfer.BringToFront();
        }

        private void RbtnMaterialRequest_Click_1(object sender, EventArgs e)
        {

            FrmMatReq MaterialRequest = new FrmMatReq();
            splitContainer1.Panel2.Controls.Clear();
            MaterialRequest.TopLevel = false;
            MaterialRequest.Parent = this.splitContainer1.Panel2;
            MaterialRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaterialRequest);
            MaterialRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaterialRequest.Width)) / 2), 0);
            MaterialRequest.WindowState = FormWindowState.Normal;
            MaterialRequest.StartPosition = FormStartPosition.CenterParent;
            MaterialRequest.Show();
            MaterialRequest.BringToFront();
        }

        private void RbtnGeneralRequest_Click_1(object sender, EventArgs e)
        {
            FrmGenMatReq GeneralMatReq = new FrmGenMatReq();
            splitContainer1.Panel2.Controls.Clear();
            GeneralMatReq.TopLevel = false;
            GeneralMatReq.Parent = this.splitContainer1.Panel2;
            GeneralMatReq.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GeneralMatReq);
            GeneralMatReq.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GeneralMatReq.Width)) / 2), 0);
            GeneralMatReq.WindowState = FormWindowState.Normal;
            GeneralMatReq.StartPosition = FormStartPosition.CenterParent;
            GeneralMatReq.Show();
            GeneralMatReq.BringToFront();
        }

        private void RbtnShearingReq_Click_1(object sender, EventArgs e)
        {
            FrmShearingRequest ShearingRequest = new FrmShearingRequest();
            splitContainer1.Panel2.Controls.Clear();
            ShearingRequest.TopLevel = false;
            ShearingRequest.Parent = this.splitContainer1.Panel2;
            ShearingRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ShearingRequest);
            ShearingRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ShearingRequest.Width)) / 2), 0);
            ShearingRequest.WindowState = FormWindowState.Normal;
            ShearingRequest.StartPosition = FormStartPosition.CenterParent;
            ShearingRequest.Show();
            ShearingRequest.BringToFront();
        }

        private void RbnReworkMatReq_Click_1(object sender, EventArgs e)
        {
            FrmReworkMaterialRequest ReworkMaterialRequest = new FrmReworkMaterialRequest();
            splitContainer1.Panel2.Controls.Clear();
            ReworkMaterialRequest.TopLevel = false;
            ReworkMaterialRequest.Parent = this.splitContainer1.Panel2;
            ReworkMaterialRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ReworkMaterialRequest);
            ReworkMaterialRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ReworkMaterialRequest.Width)) / 2), 0);
            ReworkMaterialRequest.WindowState = FormWindowState.Normal;
            ReworkMaterialRequest.StartPosition = FormStartPosition.CenterParent;
            ReworkMaterialRequest.Show();
            ReworkMaterialRequest.BringToFront();
        }

        private void RbnBnMaterialRequest_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBnRequestVsissue_Click(object sender, EventArgs e)
        {
            
        }

        private void rbtnbtnMaterialRet_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MaterialReturn", "Tbl_MatReturnHd", "Reports\\MaterialReturn.rpt", "ReturnNo", "Return No", "Reports\\MaterialReturn.rpt", "ReturnDt", "", 0, "ReturnDate", 0, 0, 0, "", "", "", "", 0, "Material Return Details", 0);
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

        private void RbnProductionEnty_Click(object sender, EventArgs e)
        {
            DataSet DS = new DataSet();
            DS = BL.Productionsettingscreenselectdt("SelectDt", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["ProductionEntry"]) == "Zig Zag Operation")
                {
                    FrmProductionEntry ProductionPlan = new FrmProductionEntry();
                    ControlsMin();
                    splitContainer1.Panel2.Controls.Clear();
                    ProductionPlan.TopLevel = false;
                    ProductionPlan.Parent = this.splitContainer1.Panel2;
                    ProductionPlan.Dock = DockStyle.None;
                    splitContainer1.Panel2.Controls.Add(ProductionPlan);
                    ProductionPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionPlan.Width)) / 2), 0);
                    ProductionPlan.WindowState = FormWindowState.Normal;
                    ProductionPlan.StartPosition = FormStartPosition.CenterParent;
                    ProductionPlan.Show();
                    ProductionPlan.BringToFront();
                }
                else
                {
                    FrmPrdEnt ProdEntry = new FrmPrdEnt();
                    splitContainer1.Panel2.Controls.Clear();
                    ProdEntry.TopLevel = false;
                    ProdEntry.Parent = this.splitContainer1.Panel2;
                    ProdEntry.Dock = DockStyle.None;
                    splitContainer1.Panel2.Controls.Add(ProdEntry);
                    ProdEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdEntry.Width)) / 2), 0);
                    ProdEntry.WindowState = FormWindowState.Normal;
                    ProdEntry.StartPosition = FormStartPosition.CenterParent;
                    ProdEntry.Show();
                    ProdEntry.BringToFront();
                }
            }
            else
            {

                FrmPrdEnt ProdEntry = new FrmPrdEnt();
                splitContainer1.Panel2.Controls.Clear();
                ProdEntry.TopLevel = false;
                ProdEntry.Parent = this.splitContainer1.Panel2;
                ProdEntry.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(ProdEntry);
                ProdEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdEntry.Width)) / 2), 0);
                ProdEntry.WindowState = FormWindowState.Normal;
                ProdEntry.StartPosition = FormStartPosition.CenterParent;
                ProdEntry.Show();
                ProdEntry.BringToFront();
            }

        }

        private void RbtnDevEntry_Click(object sender, EventArgs e)
        {
            FrmRwPrdEnt RwPrdEnt = new FrmRwPrdEnt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RwPrdEnt.TopLevel = false;
            RwPrdEnt.Parent = this.splitContainer1.Panel2;
            RwPrdEnt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RwPrdEnt);
            RwPrdEnt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RwPrdEnt.Width)) / 2), 0);
            RwPrdEnt.WindowState = FormWindowState.Normal;
            RwPrdEnt.StartPosition = FormStartPosition.CenterParent;
            RwPrdEnt.Show();
            RwPrdEnt.BringToFront();
        }

        private void RbnNpdProdEntry_Click(object sender, EventArgs e)
        {
            FrmNPDPrdEnt PartConversion = new FrmNPDPrdEnt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartConversion.TopLevel = false;
            PartConversion.Parent = this.splitContainer1.Panel2;
            PartConversion.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartConversion);
            PartConversion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartConversion.Width)) / 2), 0);
            PartConversion.WindowState = FormWindowState.Normal;
            PartConversion.StartPosition = FormStartPosition.CenterParent;
            PartConversion.Show();
            PartConversion.BringToFront();
        }

        private void RbtnJobCardColsed_Click(object sender, EventArgs e)
        {
            FrmKanbanClose Kbclose = new FrmKanbanClose();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Kbclose.TopLevel = false;
            Kbclose.Parent = this.splitContainer1.Panel2;
            Kbclose.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Kbclose);
            Kbclose.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Kbclose.Width)) / 2), 0);
            Kbclose.WindowState = FormWindowState.Normal;
            Kbclose.StartPosition = FormStartPosition.CenterParent;
            Kbclose.Show();
            Kbclose.BringToFront();
        }

        private void RbtnProdTypeVsFlowProcess_Click(object sender, EventArgs e)
        {
            FrmProdTypeVsFlowProcess ProdTypeVsFlowProcess = new FrmProdTypeVsFlowProcess();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProdTypeVsFlowProcess.TopLevel = false;
            ProdTypeVsFlowProcess.Parent = this.splitContainer1.Panel2;
            ProdTypeVsFlowProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProdTypeVsFlowProcess);
            ProdTypeVsFlowProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdTypeVsFlowProcess.Width)) / 2), 0);
            ProdTypeVsFlowProcess.WindowState = FormWindowState.Normal;
            ProdTypeVsFlowProcess.StartPosition = FormStartPosition.CenterParent;
            ProdTypeVsFlowProcess.Show();
            ProdTypeVsFlowProcess.BringToFront();
        }

        private void RbtnmachineCapacity_Click_1(object sender, EventArgs e)
        {
            FrmMachineCapacityPlan MachineCapacity = new FrmMachineCapacityPlan();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MachineCapacity.TopLevel = false;
            MachineCapacity.Parent = this.splitContainer1.Panel2;
            MachineCapacity.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MachineCapacity);
            MachineCapacity.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MachineCapacity.Width)) / 2), 0);
            MachineCapacity.WindowState = FormWindowState.Normal;
            MachineCapacity.StartPosition = FormStartPosition.CenterParent;
            MachineCapacity.Show();
            MachineCapacity.BringToFront();

        }

        private void Rbtnmachineloadanalysis_Click_2(object sender, EventArgs e)
        {
            FrmMachineLoadAnalysis Machineload = new FrmMachineLoadAnalysis();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Machineload.TopLevel = false;
            Machineload.Parent = this.splitContainer1.Panel2;
            Machineload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Machineload);
            Machineload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Machineload.Width)) / 2), 0);
            Machineload.WindowState = FormWindowState.Normal;
            Machineload.StartPosition = FormStartPosition.CenterParent;
            Machineload.Show();
            Machineload.BringToFront();
        }

        private void RbtnProductionPlanning_Click(object sender, EventArgs e)
        {
            FrmProductionPlan ProductionPlan = new FrmProductionPlan();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProductionPlan.TopLevel = false;
            ProductionPlan.Parent = this.splitContainer1.Panel2;
            ProductionPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionPlan);
            ProductionPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionPlan.Width)) / 2), 0);
            ProductionPlan.WindowState = FormWindowState.Normal;
            ProductionPlan.StartPosition = FormStartPosition.CenterParent;
            ProductionPlan.Show();
            ProductionPlan.BringToFront();
        }

        private void RbtnZigZagProductionSummary_Click(object sender, EventArgs e)
        {
            FrmProductionZigSummary ProductionPlan = new FrmProductionZigSummary();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProductionPlan.TopLevel = false;
            ProductionPlan.Parent = this.splitContainer1.Panel2;
            ProductionPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionPlan);
            ProductionPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionPlan.Width)) / 2), 0);
            ProductionPlan.WindowState = FormWindowState.Normal;
            ProductionPlan.StartPosition = FormStartPosition.CenterParent;
            ProductionPlan.Show();
            ProductionPlan.BringToFront();
        }

        private void Rbtnoperwisestockrpt_Click(object sender, EventArgs e)
        {
            FrmJobCardItemWise ProductionPlan = new FrmJobCardItemWise();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProductionPlan.TopLevel = false;
            ProductionPlan.Parent = this.splitContainer1.Panel2;
            ProductionPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionPlan);
            ProductionPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionPlan.Width)) / 2), 0);
            ProductionPlan.WindowState = FormWindowState.Normal;
            ProductionPlan.StartPosition = FormStartPosition.CenterParent;
            ProductionPlan.Show();
            ProductionPlan.BringToFront();
        }

        private void RbtnProdMasterReport_Click_1(object sender, EventArgs e)
        {
            FrmProductionSummaryRpt ProductionSummary = new FrmProductionSummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProductionSummary.TopLevel = false;
            ProductionSummary.Parent = this.splitContainer1.Panel2;
            ProductionSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionSummary);
            ProductionSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionSummary.Width)) / 2), 0);
            ProductionSummary.WindowState = FormWindowState.Normal;
            ProductionSummary.StartPosition = FormStartPosition.CenterParent;
            ProductionSummary.Show();
            ProductionSummary.BringToFront();
        }

        private void RbtnBOMDetails_Click_1(object sender, EventArgs e)
        {
            frmBOMTreeReport BomTreeRpt = new frmBOMTreeReport();
            splitContainer1.Panel2.Controls.Clear();
            BomTreeRpt.TopLevel = false;
            BomTreeRpt.Parent = this.splitContainer1.Panel2;
            BomTreeRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BomTreeRpt);
            BomTreeRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BomTreeRpt.Width)) / 2), 0);
            BomTreeRpt.WindowState = FormWindowState.Normal;
            BomTreeRpt.StartPosition = FormStartPosition.CenterParent;
            BomTreeRpt.Show();
            BomTreeRpt.BringToFront();
        }

        private void RbtnBOMReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("BomRpt", "Tbl_BOMHd", "Reports\\BomAll.rpt", "ItemCode", "Item Code", "Reports\\Bom.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "BOM", 0);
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

        private void RbtnProdSum1_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PrdEntSum", "ViwProdSummary", "Reports\\PrdEntPart.rpt", "PartNo", "Product Code", "Reports\\PrdEntPart.rpt", "ProductionDate", "", 0, "ProductionDate", 0, 0, 0, "", "", "", "", 0, "Production Entry", 1);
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

        private void rbtnJobCardDocRpt_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("JobCardDetails", "Tbl_JobCard", "Reports\\JobCardRpt.rpt", "JobCardNo", "JobCard No", "Reports\\JobCardRpt.rpt", "JobCardDate", "", 0, "JobCardDate", 0, 0, 0, "", "", "", "", 0, "JobCard", 1);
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

        private void RbtnGenReqReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();

            ReportAssign("GenMaterialReq", "Tbl_GenMatReqHd", "Reports\\GenMaterialRequest.rpt", "LocationCode", "Location Code", "Reports\\GenMaterialRequest.rpt", "", "", 0, "", 0, 1, 0, "RequestNo", "Request No", "", "", 0, "General Material Request", 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
            RepNew.OptAll.Visible = false;
        }

        private void RbtnRetstoreRpt_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ReturnToStore", "Tbl_RetStoreHd", "Reports\\ReturntoStore.rpt", "LocationCode", "Location Code", "Reports\\ReturntoStore.rpt", "", "", 0, "", 0, 1, 0, "EntryNo", "Entry No", "", "", 0, "Return To Store", 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
            RepNew.OptAll.Visible = false;
        }

        private void RbnBnMaterialRequest_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MatReq", "Tbl_MatReqHd", "Reports\\MaterialRequest.rpt", "LocationCode", "Location Code", "Reports\\MaterialRequest.rpt", "", "", 0, "", 0, 1, 0, "ReqNo", "Request No", "", "", 0, "Material Request", 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
            RepNew.OptAll.Visible = false;
        }

        private void RBtnJobcardStatus_Click_1(object sender, EventArgs e)
        {
           /* FrmJobCardStatusDetails JCStatus = new FrmJobCardStatusDetails();
            splitContainer1.Panel2.Controls.Clear();
            JCStatus.TopLevel = false;
            JCStatus.Parent = this.splitContainer1.Panel2;
            JCStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JCStatus);
            JCStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JCStatus.Width)) / 2), 0);
            JCStatus.WindowState = FormWindowState.Normal;
            JCStatus.StartPosition = FormStartPosition.CenterParent;
            JCStatus.Show();
            JCStatus.BringToFront();*/
        }

        private void RbtnOpWiseProd_Click_1(object sender, EventArgs e)
        {
            FrmProductionEntryRpt ProEntry = new FrmProductionEntryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProEntry.TopLevel = false;
            ProEntry.Parent = this.splitContainer1.Panel2;
            ProEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProEntry);
            ProEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProEntry.Width)) / 2), 0);
            ProEntry.WindowState = FormWindowState.Normal;
            ProEntry.StartPosition = FormStartPosition.CenterParent;
            ProEntry.Show();
            ProEntry.BringToFront();
        }

        private void RbtnProdRevReport_Click_1(object sender, EventArgs e)
        {
            FrmProductionRevision PrdRevision = new FrmProductionRevision();

            splitContainer1.Panel2.Controls.Clear();
            PrdRevision.TopLevel = false;
            PrdRevision.Parent = this.splitContainer1.Panel2;
            PrdRevision.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PrdRevision);
            PrdRevision.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PrdRevision.Width)) / 2), 0);
            PrdRevision.WindowState = FormWindowState.Normal;
            PrdRevision.StartPosition = FormStartPosition.CenterParent;
            PrdRevision.Show();
            PrdRevision.BringToFront();
        }

        private void ribbonButton1_Click_1(object sender, EventArgs e)
        {
            FrmJobcardVSGRNStatusNEW JobcardVSGRNStatus = new FrmJobcardVSGRNStatusNEW();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            JobcardVSGRNStatus.TopLevel = false;
            JobcardVSGRNStatus.Parent = this.splitContainer1.Panel2;
            JobcardVSGRNStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobcardVSGRNStatus);
            JobcardVSGRNStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobcardVSGRNStatus.Width)) / 2), 0);
            JobcardVSGRNStatus.WindowState = FormWindowState.Normal;
            JobcardVSGRNStatus.Show();
            JobcardVSGRNStatus.BringToFront();
        }

        private void RbnBnRequestVsissue_Click_1(object sender, EventArgs e)
        {
            FrmMatReqVsIssue MatReqVsIssue = new FrmMatReqVsIssue();
            splitContainer1.Panel2.Controls.Clear();
            MatReqVsIssue.TopLevel = false;
            MatReqVsIssue.Parent = this.splitContainer1.Panel2;
            MatReqVsIssue.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatReqVsIssue);
            MatReqVsIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatReqVsIssue.Width)) / 2), 0);
            MatReqVsIssue.WindowState = FormWindowState.Normal;
            MatReqVsIssue.StartPosition = FormStartPosition.CenterParent;
            MatReqVsIssue.Show();
            MatReqVsIssue.BringToFront();
        }

        private void RbnJobcardPnd_Click_1(object sender, EventArgs e)
        {
            FrmJobCardPrd FrmJobCardPrd = new FrmJobCardPrd();
            splitContainer1.Panel2.Controls.Clear();
            FrmJobCardPrd.TopLevel = false;
            FrmJobCardPrd.Parent = this.splitContainer1.Panel2;
            FrmJobCardPrd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmJobCardPrd);
            FrmJobCardPrd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmJobCardPrd.Width)) / 2), 0);
            FrmJobCardPrd.WindowState = FormWindowState.Normal;
            FrmJobCardPrd.StartPosition = FormStartPosition.CenterParent;
            FrmJobCardPrd.Show();
            FrmJobCardPrd.BringToFront();
        }

        private void RbtnPrdEntry_Click(object sender, EventArgs e)
        {
            FrmProductionEntryNew FrmJobCardPrd = new FrmProductionEntryNew();
            splitContainer1.Panel2.Controls.Clear();
            FrmJobCardPrd.TopLevel = false;
            FrmJobCardPrd.Parent = this.splitContainer1.Panel2;
            FrmJobCardPrd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmJobCardPrd);
            FrmJobCardPrd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmJobCardPrd.Width)) / 2), 0);
            FrmJobCardPrd.WindowState = FormWindowState.Normal;
            FrmJobCardPrd.StartPosition = FormStartPosition.CenterParent;
            FrmJobCardPrd.Show();
            FrmJobCardPrd.BringToFront();

        }

        private void RbtnFgCoverage_Click(object sender, EventArgs e)
        {

            frmFgCoverage FrmJobCardPrd = new frmFgCoverage();
            splitContainer1.Panel2.Controls.Clear();
            FrmJobCardPrd.TopLevel = false;
            FrmJobCardPrd.Parent = this.splitContainer1.Panel2;
            FrmJobCardPrd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmJobCardPrd);
            FrmJobCardPrd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmJobCardPrd.Width)) / 2), 0);
            FrmJobCardPrd.WindowState = FormWindowState.Normal;
            FrmJobCardPrd.StartPosition = FormStartPosition.CenterParent;
            FrmJobCardPrd.Show();
            FrmJobCardPrd.BringToFront();
        }

        private void RbtnDisAssembleMaterialRequest_Click(object sender, EventArgs e)
        {
            FrmDisAssembleRequest MaterialRequest = new FrmDisAssembleRequest();
            splitContainer1.Panel2.Controls.Clear();
            MaterialRequest.TopLevel = false;
            MaterialRequest.Parent = this.splitContainer1.Panel2;
            MaterialRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaterialRequest);
            MaterialRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaterialRequest.Width)) / 2), 0);
            MaterialRequest.WindowState = FormWindowState.Normal;
            MaterialRequest.StartPosition = FormStartPosition.CenterParent;
            MaterialRequest.Show();
            MaterialRequest.BringToFront();
        }

        private void RbtnDisAssemblyEntry_Click(object sender, EventArgs e)
        {
            FrmDisAssemblyEntry MaterialRequest = new FrmDisAssemblyEntry();
            splitContainer1.Panel2.Controls.Clear();
            MaterialRequest.TopLevel = false;
            MaterialRequest.Parent = this.splitContainer1.Panel2;
            MaterialRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaterialRequest);
            MaterialRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaterialRequest.Width)) / 2), 0);
            MaterialRequest.WindowState = FormWindowState.Normal;
            MaterialRequest.StartPosition = FormStartPosition.CenterParent;
            MaterialRequest.Show();
            MaterialRequest.BringToFront();
        }

        private void Rbtnmach_Click(object sender, EventArgs e)
        {
            MachineVsSummary MachineRequest = new MachineVsSummary();
            splitContainer1.Panel2.Controls.Clear();
            MachineRequest.TopLevel = false;
            MachineRequest.Parent = this.splitContainer1.Panel2;
            MachineRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MachineRequest);
            MachineRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MachineRequest.Width)) / 2), 0);
            MachineRequest.WindowState = FormWindowState.Normal;
            MachineRequest.StartPosition = FormStartPosition.CenterParent;
            MachineRequest.Show();
            MachineRequest.BringToFront();
        }

        private void RbtnProdrbt_Click(object sender, EventArgs e)
        {
            FrmProductionItemSummaryReport MachineRequest = new FrmProductionItemSummaryReport();
            splitContainer1.Panel2.Controls.Clear();
            MachineRequest.TopLevel = false;
            MachineRequest.Parent = this.splitContainer1.Panel2;
            MachineRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MachineRequest);
            MachineRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MachineRequest.Width)) / 2), 0);
            MachineRequest.WindowState = FormWindowState.Normal;
            MachineRequest.StartPosition = FormStartPosition.CenterParent;
            MachineRequest.Show();
            MachineRequest.BringToFront();
        }

        private void RbtnShiftMaster_Click(object sender, EventArgs e)
        {
            FrmShift1 Shift = new FrmShift1();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnCustomizedReport_Click(object sender, EventArgs e)
        {
            FrmProductionCustomizedReporttMDI InvoiceItemGraph = new FrmProductionCustomizedReporttMDI();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnPartConvertionSummaryRpt_Click(object sender, EventArgs e)
        {
            FrmPartConvertionSummaryRpt Shift = new FrmPartConvertionSummaryRpt();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnProductionDash_Click(object sender, EventArgs e)
        {

           
        }

        private void Rbn_ProductionEntryReports_Click(object sender, EventArgs e)
        {
            FrmProductionEntryReports Shift = new FrmProductionEntryReports();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnOperatorwiseDashboard_Click(object sender, EventArgs e)
        {

           
        }

        private void Rbtnproddashboard_Click(object sender, EventArgs e)
        {
            FrmProductionDashboard InvoiceItemGraph = new FrmProductionDashboard();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnOperatorWiseOp_Click(object sender, EventArgs e)
        {
            OperatorwiseOperation InvoiceItemGraph = new OperatorwiseOperation();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnMachineWiseProduction_Click(object sender, EventArgs e)
        {

            FrmMachineWiseProductionEnt Shift = new FrmMachineWiseProductionEnt();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbnBatchNo_Click(object sender, EventArgs e)
        {
            FrmBatchNo Shift = new FrmBatchNo();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnMachineMapping_Click(object sender, EventArgs e)
        {
            FrmMachineMapping Shift = new FrmMachineMapping();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnJobpriority_Click(object sender, EventArgs e)
        {

            FrmJobPrioritySetting Shift = new FrmJobPrioritySetting();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnOperationWiseItemDetails_Click(object sender, EventArgs e)
        {
            FrmOperationWiseItemDetails InvoiceItemGraph = new FrmOperationWiseItemDetails();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnOperationOredr_Click(object sender, EventArgs e)
        {
            FrmOperationOrderMaster OperationOrderMaster = new FrmOperationOrderMaster();
            splitContainer1.Panel2.Controls.Clear();
            OperationOrderMaster.TopLevel = false;
            OperationOrderMaster.Parent = this.splitContainer1.Panel2;
            OperationOrderMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OperationOrderMaster);
            OperationOrderMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OperationOrderMaster.Width)) / 2), 0);
            OperationOrderMaster.WindowState = FormWindowState.Normal;
            OperationOrderMaster.StartPosition = FormStartPosition.CenterParent;
            OperationOrderMaster.Show();
            OperationOrderMaster.BringToFront();
        }

        private void RbtnProdProcess_Click(object sender, EventArgs e)
        {
            FrmProductionProcess OperationOrderMaster = new FrmProductionProcess();
            splitContainer1.Panel2.Controls.Clear();
            OperationOrderMaster.TopLevel = false;
            OperationOrderMaster.Parent = this.splitContainer1.Panel2;
            OperationOrderMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OperationOrderMaster);
            OperationOrderMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OperationOrderMaster.Width)) / 2), 0);
            OperationOrderMaster.WindowState = FormWindowState.Normal;
            OperationOrderMaster.StartPosition = FormStartPosition.CenterParent;
            OperationOrderMaster.Show();
            OperationOrderMaster.BringToFront();
        }

        private void RbtnprductionStageWse_Click(object sender, EventArgs e)
        {
            FrmOperationStageWiseReport Shift = new FrmOperationStageWiseReport();
            splitContainer1.Panel2.Controls.Clear();
            Shift.TopLevel = false;
            Shift.Parent = this.splitContainer1.Panel2;
            Shift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Shift);
            Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
            Shift.WindowState = FormWindowState.Normal;
            Shift.StartPosition = FormStartPosition.CenterParent;
            Shift.Show();
            Shift.BringToFront();
        }

        private void RbtnCNCPrdEntry_Click(object sender, EventArgs e)
        {
            FrmCNCProductionEntryNew OperationOrderMaster = new FrmCNCProductionEntryNew();
            splitContainer1.Panel2.Controls.Clear();
            OperationOrderMaster.TopLevel = false;
            OperationOrderMaster.Parent = this.splitContainer1.Panel2;
            OperationOrderMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OperationOrderMaster);
            OperationOrderMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OperationOrderMaster.Width)) / 2), 0);
            OperationOrderMaster.WindowState = FormWindowState.Normal;
            OperationOrderMaster.StartPosition = FormStartPosition.CenterParent;
            OperationOrderMaster.Show();
            OperationOrderMaster.BringToFront();
        }

        private void RtpnMachineIdealHour_Click(object sender, EventArgs e)
        {
            FrmMachineIdealHours OperationOrderMaster = new FrmMachineIdealHours();
            splitContainer1.Panel2.Controls.Clear();
            OperationOrderMaster.TopLevel = false;
            OperationOrderMaster.Parent = this.splitContainer1.Panel2;
            OperationOrderMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OperationOrderMaster);
            OperationOrderMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OperationOrderMaster.Width)) / 2), 0);
            OperationOrderMaster.WindowState = FormWindowState.Normal;
            OperationOrderMaster.StartPosition = FormStartPosition.CenterParent;
            OperationOrderMaster.Show();
            OperationOrderMaster.BringToFront();
        }

        private void RbnJobcardStatus_Click(object sender, EventArgs e)
        {
            FrmJobCardStatusDetails JCStatus = new FrmJobCardStatusDetails();
            splitContainer1.Panel2.Controls.Clear();
            JCStatus.TopLevel = false;
            JCStatus.Parent = this.splitContainer1.Panel2;
            JCStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JCStatus);
            JCStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JCStatus.Width)) / 2), 0);
            JCStatus.WindowState = FormWindowState.Normal;
            JCStatus.StartPosition = FormStartPosition.CenterParent;
            JCStatus.Show();
            JCStatus.BringToFront();
        }

        private void RbtnMachine1_Click(object sender, EventArgs e)
        {
            FrmMachineWorkingHours JCStatus = new FrmMachineWorkingHours();
            splitContainer1.Panel2.Controls.Clear();
            JCStatus.TopLevel = false;
            JCStatus.Parent = this.splitContainer1.Panel2;
            JCStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JCStatus);
            JCStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JCStatus.Width)) / 2), 0);
            JCStatus.WindowState = FormWindowState.Normal;
            JCStatus.StartPosition = FormStartPosition.CenterParent;
            JCStatus.Show();
            JCStatus.BringToFront();
        }

        private void rbtnJobcardOperationWiseDrawingDetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("JobcardOperation", "viwjobarddrawing", "Reports\\JobcardDrawing.rpt", "JobCardNo", "JobCard", "Reports\\JobcardDrawing.rpt", "", "", 0, "", 0, 1, 0, "ItemCode", "Item Code", "", "", 0, "JobCard-OperationWise", 0);
            //ReportAssign("JobcardOperation", "viwjobarddrawing", "Reports\\JobcardDrawing.rpt", "JobCardNo", "JobCard", "Reports\\JobcardDrawing.rpt", "ItemCode", "Item Code", 0, "Item Code", 0, 1, 0, "OpCode", "Operation", "", "", 0, "JobCard-OperationWise",1);
            //ReportAssign("JobcardOperation", "viwjobarddrawing", "Reports\\JobcardDrawing.rpt", "JobCardNo", "JobCard No", "Reports\\JobcardDrawing.rpt", "JobCardDate", "JobCard Date", 0, "", 0, 1, 0, "ItemCode", "Item Code", "OpCode", "Operation Code", 0, "JobCard-OperationWise",1);
            ReportAssign("JobcardOperation", "viwjobarddrawing", "Reports\\JobcardDrawing.rpt", "JobCardNo", "JobCard No", "Reports\\JobcardDrawing.rpt", "", "", 0, "JobCardDate", 0, 1, 0, "ItemCode", "Item Code", "OpCode", "Operation Code", 0, "Jobcard Operation Wise Drawing ", 1);
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
            RepNew.OptBetweenDates.Visible = true;

        }

        private void Rbtn_FinalProductRequsition_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Final Product Requisition");
            FrmFianlProductRequstion FianlProductRequstion = new FrmFianlProductRequstion();
            splitContainer1.Panel2.Controls.Clear();
            FianlProductRequstion.TopLevel = false;
            FianlProductRequstion.Parent = this.splitContainer1.Panel2;
            FianlProductRequstion.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FianlProductRequstion);
            FianlProductRequstion.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FianlProductRequstion.Width)) / 2), 0);
            FianlProductRequstion.WindowState = FormWindowState.Normal;
            FianlProductRequstion.StartPosition = FormStartPosition.CenterParent;
            FianlProductRequstion.Show();
            FianlProductRequstion.BringToFront();
        }

        private void Rbtn_ProductionProcessCost_Click(object sender, EventArgs e)
        {
            FrmProductionProcessCost ProductionProcessCost = new FrmProductionProcessCost();
            splitContainer1.Panel2.Controls.Clear();
            ProductionProcessCost.TopLevel = false;
            ProductionProcessCost.Parent = this.splitContainer1.Panel2;
            ProductionProcessCost.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionProcessCost);
            ProductionProcessCost.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionProcessCost.Width)) / 2), 0);
            ProductionProcessCost.WindowState = FormWindowState.Normal;
            ProductionProcessCost.StartPosition = FormStartPosition.CenterParent;
            ProductionProcessCost.Show();
            ProductionProcessCost.BringToFront();
        }

        private void Rbn_PrdProcessCostReport_Click(object sender, EventArgs e)
        {
            FrmProductionProcessCostReport ProductionProcessCostReport = new FrmProductionProcessCostReport();
            splitContainer1.Panel2.Controls.Clear();
            ProductionProcessCostReport.TopLevel = false;
            ProductionProcessCostReport.Parent = this.splitContainer1.Panel2;
            ProductionProcessCostReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionProcessCostReport);
            ProductionProcessCostReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionProcessCostReport.Width)) / 2), 0);
            ProductionProcessCostReport.WindowState = FormWindowState.Normal;
            ProductionProcessCostReport.StartPosition = FormStartPosition.CenterParent;
            ProductionProcessCostReport.Show();
            ProductionProcessCostReport.BringToFront();
        }

        private void RbtnPrdEntryIdealHoursReport_Click(object sender, EventArgs e)
        {
            FrmProductionEntryidealHouresReport ProductionProcessCostReport = new FrmProductionEntryidealHouresReport();
            splitContainer1.Panel2.Controls.Clear();
            ProductionProcessCostReport.TopLevel = false;
            ProductionProcessCostReport.Parent = this.splitContainer1.Panel2;
            ProductionProcessCostReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionProcessCostReport);
            ProductionProcessCostReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionProcessCostReport.Width)) / 2), 0);
            ProductionProcessCostReport.WindowState = FormWindowState.Normal;
            ProductionProcessCostReport.StartPosition = FormStartPosition.CenterParent;
            ProductionProcessCostReport.Show();
            ProductionProcessCostReport.BringToFront();
        }

        private void RgrpOrderProcessTransaction_DialogLauncherClick(object sender, EventArgs e)
        {

        }

        private void RbtnPlanVsActual_Click(object sender, EventArgs e)
        {
            FrmPlanVsActual PlanVsActual = new FrmPlanVsActual();
            splitContainer1.Panel2.Controls.Clear();
            PlanVsActual.TopLevel = false;
            PlanVsActual.Parent = this.splitContainer1.Panel2;
            PlanVsActual.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PlanVsActual);
            PlanVsActual.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PlanVsActual.Width)) / 2), 0);
            PlanVsActual.WindowState = FormWindowState.Normal;
            PlanVsActual.StartPosition = FormStartPosition.CenterParent;
            PlanVsActual.Show();
            PlanVsActual.BringToFront();
        }

        private void Rbn_FinalProductionReport_Click(object sender, EventArgs e)
        {
            FrmFinalProductReqestionReport FinalProductReqestionReport = new FrmFinalProductReqestionReport();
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

        private void ribbonButton2_Click_1(object sender, EventArgs e)
        {
            Batch_Creation BatchCreation = new Batch_Creation();
            splitContainer1.Panel2.Controls.Clear();
            BatchCreation.TopLevel = false;
            BatchCreation.Parent = this.splitContainer1.Panel2;
            BatchCreation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BatchCreation);
            BatchCreation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BatchCreation.Width)) / 2), 0);
            BatchCreation.WindowState = FormWindowState.Normal;
            BatchCreation.StartPosition = FormStartPosition.CenterParent;
            BatchCreation.Show();
            BatchCreation.BringToFront();
        }

        private void rbtnBatchCreation_Click(object sender, EventArgs e)
        {
            BatchCreation_Flow_Process BatchCreation_Flow_Process = new BatchCreation_Flow_Process();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BatchCreation_Flow_Process.TopLevel = false;
            BatchCreation_Flow_Process.Parent = this.splitContainer1.Panel2;
            BatchCreation_Flow_Process.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BatchCreation_Flow_Process);
            BatchCreation_Flow_Process.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BatchCreation_Flow_Process.Width)) / 2), 0);
            BatchCreation_Flow_Process.WindowState = FormWindowState.Normal;
            BatchCreation_Flow_Process.StartPosition = FormStartPosition.CenterParent;
            BatchCreation_Flow_Process.Show();
            BatchCreation_Flow_Process.BringToFront();
        }

        private void RbtnFgCoverage_DoubleClick(object sender, EventArgs e)
        {

        }

        private void RbtnUnitVsPartMap_Click(object sender, EventArgs e)
        {
            UnitVsPartMapping UnitVsPart = new UnitVsPartMapping();
            splitContainer1.Panel2.Controls.Clear();
            UnitVsPart.TopLevel = false;
            UnitVsPart.Parent = this.splitContainer1.Panel2;
            UnitVsPart.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(UnitVsPart);
            UnitVsPart.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(UnitVsPart.Width)) / 2), 0);
            UnitVsPart.WindowState = FormWindowState.Normal;
            UnitVsPart.StartPosition = FormStartPosition.CenterParent;
            UnitVsPart.Show();
            UnitVsPart.BringToFront();

        }

        private void RbtnJobcardTraceability_Click(object sender, EventArgs e)
        {

            JobcardTraceability JobcardTrace = new JobcardTraceability();
            splitContainer1.Panel2.Controls.Clear();
            JobcardTrace.TopLevel = false;
            JobcardTrace.Parent = this.splitContainer1.Panel2;
            JobcardTrace.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobcardTrace);
            JobcardTrace.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobcardTrace.Width)) / 2), 0);
            JobcardTrace.WindowState = FormWindowState.Normal;
            JobcardTrace.StartPosition = FormStartPosition.CenterParent;
            JobcardTrace.Show();
            JobcardTrace.BringToFront();
        }

        private void RbtnShearingLayoutApproval_Click(object sender, EventArgs e)
        {

            ShearingLayoutApproval JobcardTrace = new ShearingLayoutApproval();
            splitContainer1.Panel2.Controls.Clear();
            JobcardTrace.TopLevel = false;
            JobcardTrace.Parent = this.splitContainer1.Panel2;
            JobcardTrace.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobcardTrace);
            JobcardTrace.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobcardTrace.Width)) / 2), 0);
            JobcardTrace.WindowState = FormWindowState.Normal;
            JobcardTrace.StartPosition = FormStartPosition.CenterParent;
            JobcardTrace.Show();
            JobcardTrace.BringToFront();
        }

        private void RbtnPendingProductionEntry_Click(object sender, EventArgs e)
        {
            PendingProductionEntry ProductionEntry = new PendingProductionEntry();
            splitContainer1.Panel2.Controls.Clear();
            ProductionEntry.TopLevel = false;
            ProductionEntry.Parent = this.splitContainer1.Panel2;
            ProductionEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionEntry);
            ProductionEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionEntry.Width)) / 2), 0);
            ProductionEntry.WindowState = FormWindowState.Normal;
            ProductionEntry.StartPosition = FormStartPosition.CenterParent;
            ProductionEntry.Show();
            ProductionEntry.BringToFront();

        }

        private void RbtnShearingPlan_Click(object sender, EventArgs e)
        {
            ShearingPlan ShearingPlan = new ShearingPlan();
            splitContainer1.Panel2.Controls.Clear();
            ShearingPlan.TopLevel = false;
            ShearingPlan.Parent = this.splitContainer1.Panel2;
            ShearingPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ShearingPlan);
            ShearingPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ShearingPlan.Width)) / 2), 0);
            ShearingPlan.WindowState = FormWindowState.Normal;
            ShearingPlan.StartPosition = FormStartPosition.CenterParent;
            ShearingPlan.Show();
            ShearingPlan.BringToFront();

        }

        private void RbtnJobcardTrace_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Jobcard Trace", "jobtrac", "Reports\\JobcardTrace.rpt", "JobCardNo", "JobCard No", "Reports\\JobcardTrace.rpt", "JobCardDate", "", 0, "JobCard Date", 0, 0, 0, "", "", "", "", 0, "Jobcard Trace", 1);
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

      

      

                     
    }
}
