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
    public partial class frmToolMDInew : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
       
    
        //**//Transaction Screens//**//
        FrmRepNew RepNew = new FrmRepNew();

       // frmFlowProcess FlowProcess = new frmFlowProcess();
    
        FrmReport Report = new FrmReport();
       
        frmMCSprint MscPrint = new frmMCSprint();
        

        
     
        //private int childFormNumber = 0;

        public frmToolMDInew()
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
            this.Text = "Tool -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = RbnOrderProcess.Height;
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
            MdlAuto.ModuleName = "Tool";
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
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RBtnJobCardReport")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RBtnJobCardReport);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnSummaryReport);
                        //}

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
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Tool Maintenance", "");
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
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RBtnJobCardReport")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RBtnJobCardReport, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnSummaryReport, Dt);
                        //}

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

        private void RbtnToolMaster_Click(object sender, EventArgs e)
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

        private void RbtnToolFamily_Click(object sender, EventArgs e)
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

        private void RbtnBreakDownReq_Click(object sender, EventArgs e)
        {
            FrmMacBrkReqTool BDReqTool = new FrmMacBrkReqTool();
            ControlsMin();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BDReqTool.TopLevel = false;
            BDReqTool.Parent = this.splitContainer1.Panel2;
            BDReqTool.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BDReqTool);
            BDReqTool.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BDReqTool.Width)) / 2), 0);
            BDReqTool.WindowState = FormWindowState.Normal;
            BDReqTool.StartPosition = FormStartPosition.CenterParent;
            BDReqTool.Show();
            BDReqTool.BringToFront(); 
        }

        private void RbtnBreakDownTool_Click(object sender, EventArgs e)
        {
            FrmMacBrkDownMainTool BDMainTool = new FrmMacBrkDownMainTool();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BDMainTool.TopLevel = false;
            BDMainTool.Parent = this.splitContainer1.Panel2;
            BDMainTool.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BDMainTool);
            BDMainTool.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BDMainTool.Width)) / 2), 0);
            BDMainTool.WindowState = FormWindowState.Normal;
            BDMainTool.StartPosition = FormStartPosition.CenterParent;
            BDMainTool.Show();
            BDMainTool.BringToFront(); 
        }

        private void RbtnToolHistoryRpt_Click(object sender, EventArgs e)
        {
            MdlAuto.ToolHistoryNewFormat = 2;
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

        private void frmToolMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            //this.Text = "Tool -" + MdlAuto.StrAccYear;
            this.Text = "Project -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnOrderProcess.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void RbtnBOMTemplate_Click(object sender, EventArgs e)
        {
            FrmBOMTemplate BOMTemplate = new FrmBOMTemplate();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BOMTemplate.TopLevel = false;
            BOMTemplate.Parent = this.splitContainer1.Panel2;
            BOMTemplate.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BOMTemplate);
            BOMTemplate.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BOMTemplate.Width)) / 2), 0);
            BOMTemplate.WindowState = FormWindowState.Normal;
            BOMTemplate.Show();
            BOMTemplate.BringToFront();

        }

        private void RbtnToolInternalwono_Click(object sender, EventArgs e)
        {
            FrmInternalWo InternalWo = new FrmInternalWo();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InternalWo.TopLevel = false;
            InternalWo.Parent = this.splitContainer1.Panel2;
            InternalWo.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InternalWo);
            InternalWo.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InternalWo.Width)) / 2), 0);
            InternalWo.WindowState = FormWindowState.Normal;
            InternalWo.Show();
            InternalWo.BringToFront();
        }

        private void RbtnToolBom_Click(object sender, EventArgs e)
        {
            FrmToolBOM ToolBOM = new FrmToolBOM();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolBOM.TopLevel = false;
            ToolBOM.Parent = this.splitContainer1.Panel2;
            ToolBOM.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolBOM);
            ToolBOM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolBOM.Width)) / 2), 0);
            ToolBOM.WindowState = FormWindowState.Normal;
            ToolBOM.Show();
            ToolBOM.BringToFront();
            
        }

        private void RbtnToolFlowprocess_Click(object sender, EventArgs e)
        {
            FrmToolFlowProcess ToolFlowProcess = new FrmToolFlowProcess();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolFlowProcess.TopLevel = false;
            ToolFlowProcess.Parent = this.splitContainer1.Panel2;
            ToolFlowProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolFlowProcess);
            ToolFlowProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolFlowProcess.Width)) / 2), 0);
            ToolFlowProcess.WindowState = FormWindowState.Normal;
            ToolFlowProcess.Show();
            ToolFlowProcess.BringToFront();
        }

        private void RbtnToolMatRequest_Click(object sender, EventArgs e)
        {
            FrmToolMaterialReq ToolMaterialReq = new FrmToolMaterialReq();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolMaterialReq.TopLevel = false;
            ToolMaterialReq.Parent = this.splitContainer1.Panel2;
            ToolMaterialReq.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolMaterialReq);
            ToolMaterialReq.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolMaterialReq.Width)) / 2), 0);
            ToolMaterialReq.WindowState = FormWindowState.Normal;
            ToolMaterialReq.Show();
            ToolMaterialReq.BringToFront();
            
        }

        private void RbtnToolMatissue_Click(object sender, EventArgs e)
        {

            FrmToolMaterialIssue ToolMaterialIssue = new FrmToolMaterialIssue();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolMaterialIssue.TopLevel = false;
            ToolMaterialIssue.Parent = this.splitContainer1.Panel2;
            ToolMaterialIssue.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolMaterialIssue);
            ToolMaterialIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolMaterialIssue.Width)) / 2), 0);
            ToolMaterialIssue.WindowState = FormWindowState.Normal;
            ToolMaterialIssue.Show();
            ToolMaterialIssue.BringToFront();
            
        }

        private void RbtnToolProductionEntry_Click(object sender, EventArgs e)
        {

            FrmToolPrdEntry ToolPrdEntry = new FrmToolPrdEntry();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolPrdEntry.TopLevel = false;
            ToolPrdEntry.Parent = this.splitContainer1.Panel2;
            ToolPrdEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolPrdEntry);
            ToolPrdEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolPrdEntry.Width)) / 2), 0);
            ToolPrdEntry.WindowState = FormWindowState.Normal;
            ToolPrdEntry.Show();
            ToolPrdEntry.BringToFront();
        }

        private void RbtnToolProdSumyRpt_Click(object sender, EventArgs e)
        {

            FrmToolProductionSummary ToolProductionSummary = new FrmToolProductionSummary();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolProductionSummary.TopLevel = false;
            ToolProductionSummary.Parent = this.splitContainer1.Panel2;
            ToolProductionSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolProductionSummary);
            ToolProductionSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolProductionSummary.Width)) / 2), 0);
            ToolProductionSummary.WindowState = FormWindowState.Normal;
            ToolProductionSummary.Show();
            ToolProductionSummary.BringToFront();
        }

        private void RbtnToolFlowprocReport_Click(object sender, EventArgs e)
        {
            FrmToolFlowprocessReport ToolFlowprocessReport = new FrmToolFlowprocessReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ToolFlowprocessReport.TopLevel = false;
            ToolFlowprocessReport.Parent = this.splitContainer1.Panel2;
            ToolFlowprocessReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolFlowprocessReport);
            ToolFlowprocessReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolFlowprocessReport.Width)) / 2), 0);
            ToolFlowprocessReport.WindowState = FormWindowState.Normal;
            ToolFlowprocessReport.Show();
            ToolFlowprocessReport.BringToFront();

        }

        private void RbtnItemVsStageWiseReport_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 1;
            FrmItemVsStageWiseReport GenReqIss = new FrmItemVsStageWiseReport();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();

        }

        private void Rtbnkush_Click(object sender, EventArgs e)
        {
            FrmMaterialCutList GenReqIss = new FrmMaterialCutList();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void Rbtnmanprocess_Click(object sender, EventArgs e)
        {
            FrmMaterialStatusReport GenReqIss = new FrmMaterialStatusReport();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnItemMasterTemplate_Click(object sender, EventArgs e)
        {
            FrmItemMasterTemp ItemMasterTemp = new FrmItemMasterTemp();
            splitContainer1.Panel2.Controls.Clear();
            ItemMasterTemp.TopLevel = false;
            ItemMasterTemp.Parent = this.splitContainer1.Panel2;
            ItemMasterTemp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemMasterTemp);
            ItemMasterTemp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemMasterTemp.Width)) / 2), 0);
            ItemMasterTemp.WindowState = FormWindowState.Normal;
            ItemMasterTemp.StartPosition = FormStartPosition.CenterParent;
            ItemMasterTemp.Show();
            ItemMasterTemp.BringToFront();

        }

        private void RbtnItemMasterDrawingUpload_Click(object sender, EventArgs e)
        {
            ItemMasterTemplate ItemMasterDrawingUpload = new ItemMasterTemplate();
            splitContainer1.Panel2.Controls.Clear();
            ItemMasterDrawingUpload.TopLevel = false;
            ItemMasterDrawingUpload.Parent = this.splitContainer1.Panel2;
            ItemMasterDrawingUpload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemMasterDrawingUpload);
            ItemMasterDrawingUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemMasterDrawingUpload.Width)) / 2), 0);
            ItemMasterDrawingUpload.WindowState = FormWindowState.Normal;
            ItemMasterDrawingUpload.StartPosition = FormStartPosition.CenterParent;
            ItemMasterDrawingUpload.Show();
            ItemMasterDrawingUpload.BringToFront();
        }

        private void RbtnGenerateBOM_Click(object sender, EventArgs e)
        {
            FrmGenerateBom GenerateBom = new FrmGenerateBom();
            splitContainer1.Panel2.Controls.Clear();
            GenerateBom.TopLevel = false;
            GenerateBom.Parent = this.splitContainer1.Panel2;
            GenerateBom.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenerateBom);
            GenerateBom.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenerateBom.Width)) / 2), 0);
            GenerateBom.WindowState = FormWindowState.Normal;
            GenerateBom.StartPosition = FormStartPosition.CenterParent;
            GenerateBom.Show();
            GenerateBom.BringToFront();
        }

        private void RbtnDraRntnItemDrawingApp_Click(object sender, EventArgs e)
        {
            FrmItemDrawingApp ItemDrawingApp = new FrmItemDrawingApp();
            splitContainer1.Panel2.Controls.Clear();
            ItemDrawingApp.TopLevel = false;
            ItemDrawingApp.Parent = this.splitContainer1.Panel2;
            ItemDrawingApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemDrawingApp);
            ItemDrawingApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemDrawingApp.Width)) / 2), 0);
            ItemDrawingApp.WindowState = FormWindowState.Normal;
            ItemDrawingApp.StartPosition = FormStartPosition.CenterParent;
            ItemDrawingApp.Show();
            ItemDrawingApp.BringToFront();
        }
        
        private void RbtnItemDrawRpt_Click(object sender, EventArgs e)
        {
            FrmItemDrawingReport ItemDrawingReport = new FrmItemDrawingReport();
            splitContainer1.Panel2.Controls.Clear();
            ItemDrawingReport.TopLevel = false;
            ItemDrawingReport.Parent = this.splitContainer1.Panel2;
            ItemDrawingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemDrawingReport);
            ItemDrawingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemDrawingReport.Width)) / 2), 0);
            ItemDrawingReport.WindowState = FormWindowState.Normal;
            ItemDrawingReport.StartPosition = FormStartPosition.CenterParent;
            ItemDrawingReport.Show();
            ItemDrawingReport.BringToFront();
        }

        private void RbtnItemmasterDrawingReport_Click(object sender, EventArgs e)
        {
            ItemMasterTempReport ItemMasterTempReport = new ItemMasterTempReport();
            splitContainer1.Panel2.Controls.Clear();
            ItemMasterTempReport.TopLevel = false;
            ItemMasterTempReport.Parent = this.splitContainer1.Panel2;
            ItemMasterTempReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemMasterTempReport);
            ItemMasterTempReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemMasterTempReport.Width)) / 2), 0);
            ItemMasterTempReport.WindowState = FormWindowState.Normal;
            ItemMasterTempReport.StartPosition = FormStartPosition.CenterParent;
            ItemMasterTempReport.Show();
            ItemMasterTempReport.BringToFront();
        }

        private void RbtnPtrReport_Click(object sender, EventArgs e)
        {
            FrmPTRReport PTRReport = new FrmPTRReport();
            splitContainer1.Panel2.Controls.Clear();
            PTRReport.TopLevel = false;
            PTRReport.Parent = this.splitContainer1.Panel2;
            PTRReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PTRReport);
            PTRReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PTRReport.Width)) / 2), 0);
            PTRReport.WindowState = FormWindowState.Normal;
            PTRReport.StartPosition = FormStartPosition.CenterParent;
            PTRReport.Show();
            PTRReport.BringToFront();
        }

        private void RbtnMatCost_Click(object sender, EventArgs e)
        {
            FrmMaterialCost PTRReport = new FrmMaterialCost();
            splitContainer1.Panel2.Controls.Clear();
            PTRReport.TopLevel = false;
            PTRReport.Parent = this.splitContainer1.Panel2;
            PTRReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PTRReport);
            PTRReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PTRReport.Width)) / 2), 0);
            PTRReport.WindowState = FormWindowState.Normal;
            PTRReport.StartPosition = FormStartPosition.CenterParent;
            PTRReport.Show();
            PTRReport.BringToFront();
        }

        private void RbtnMachineCost_Click(object sender, EventArgs e)
        {
            FrmMachineCost PTRReport = new FrmMachineCost();
            splitContainer1.Panel2.Controls.Clear();
            PTRReport.TopLevel = false;
            PTRReport.Parent = this.splitContainer1.Panel2;
            PTRReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PTRReport);
            PTRReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PTRReport.Width)) / 2), 0);
            PTRReport.WindowState = FormWindowState.Normal;
            PTRReport.StartPosition = FormStartPosition.CenterParent;
            PTRReport.Show();
            PTRReport.BringToFront();
        }

        private void RbtnPoAlternateMap_Click(object sender, EventArgs e)
        {

            FrmPOAlternatemapping PTRReport = new FrmPOAlternatemapping();
            splitContainer1.Panel2.Controls.Clear();
            PTRReport.TopLevel = false;
            PTRReport.Parent = this.splitContainer1.Panel2;
            PTRReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PTRReport);
            PTRReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PTRReport.Width)) / 2), 0);
            PTRReport.WindowState = FormWindowState.Normal;
            PTRReport.StartPosition = FormStartPosition.CenterParent;
            PTRReport.Show();
            PTRReport.BringToFront();
        }

        private void RbtnToolBomReport_Click(object sender, EventArgs e)
        {
            FrmToolBomReport PTRReport = new FrmToolBomReport();
            splitContainer1.Panel2.Controls.Clear();
            PTRReport.TopLevel = false;
            PTRReport.Parent = this.splitContainer1.Panel2;
            PTRReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PTRReport);
            PTRReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PTRReport.Width)) / 2), 0);
            PTRReport.WindowState = FormWindowState.Normal;
            PTRReport.StartPosition = FormStartPosition.CenterParent;
            PTRReport.Show();
            PTRReport.BringToFront();
        }

      
    }
}
