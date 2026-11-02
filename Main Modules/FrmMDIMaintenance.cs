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
    public partial class FrmMDIMaintenance : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();


        FrmMacChkList MacChkList = new FrmMacChkList();
        FrmMacVsChkListMap MacChkListMap = new FrmMacVsChkListMap();
        FrmMainType MainType = new FrmMainType();
        FrmSpare Spare = new FrmSpare();
        FrmMainReason MReason = new FrmMainReason();
        FrmRepNew RepNew = new FrmRepNew();

        FrmMachineMaintenanceSchedule MainSch = new FrmMachineMaintenanceSchedule();
        FrmMacBrkReq BDReq = new FrmMacBrkReq();
        FrmMacBrkDownMain BDMain = new FrmMacBrkDownMain();
        FrmMaintenanceScheduleConf MainSchConf = new FrmMaintenanceScheduleConf();

        //**//Transaction Screens//**//
      //  FrmSupGrn SupplierGrn = new FrmSupGrn();
        FrmMatIssue MatIssue = new FrmMatIssue();
        FrmDisAssembleRequest MatReq = new FrmDisAssembleRequest();

        //**//Reports Screens//**// 
   
        
        public FrmMDIMaintenance()
        {
            InitializeComponent();
        }

        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
   int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet, string AccountYear)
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
            MdlAuto.StrRptAccYear = AccountYear;
        }

        private void ControlsMin()
        {
            MainType.Hide();
            MacChkList.Hide();
            MacChkListMap.Hide();
            Spare.Hide();
            MReason.Hide();
            MainSch.Hide();
            BDMain.Hide();
            BDReq.Hide();
            MainSchConf.Hide();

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
                for (int i = 0; i <= RbnMaintenance.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnMaintenance.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))  
                        {
                            try
                            {
                                string name = RbnMaintenance.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnMaintenance.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception Ex)
                            {
                               // MessageBox.Show(Ex.ToString());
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

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnMaintenance.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnMaintenance.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnMaintenance.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnMaintenance.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        if (RbnMaintenance.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenRpt")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnScreenRpt, Dt);
                        }

                        if (RbnMaintenance.Tabs[i].Groups[0].Items[j].Name == "RbtnMainOther")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMainOther, Dt);
                        }

                       
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Maintenance", "");
            int j;
            for (int i = 0; i <= RbnMaintenance.Tabs.Count - 1; i++)
            {

                for (j = 0; j <= RbnMaintenance.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnMaintenance.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnMaintenance.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    
                    else if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnMaintenance.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnMaintenance.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnMaintenance.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        if (RbnMaintenance.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenRpt")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnScreenRpt, Dt);
                        }

                        if (RbnMaintenance.Tabs[i].Groups[0].Items[j].Name == "RbtnMainOther")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMainOther, Dt);
                        }
                    }
                }

            }
        }

        private void RepNewAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
   int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet, string Accountyear)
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
            MdlAuto.StrRptAccYear = Accountyear;
        }

        private void RbtnSubcontractorGRNPendingReport_Click(object sender, EventArgs e)
        {
           
        }

      
        private void RbBtnTariff_Click(object sender, EventArgs e)
        {
           

        }

        

        private void RbnBtnRetGrnReports_Click(object sender, EventArgs e)
        {
           
        }

        private void FrmMDIMaintenance_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Maintenance -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnMaintenance.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void FrmMDIMaintenance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                foreach (Control ReportControls in this.splitContainer1.Panel2.Controls)
                {
                    if (ReportControls.Name == "FrmRepNew")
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

        private void RbnBtnMainType_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MainType.TopLevel = false;
            MainType.Parent = this.splitContainer1.Panel2;
            MainType.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MainType);
            MainType.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MainType.Width)) / 2), 0);
            MainType.WindowState = FormWindowState.Normal;
            MainType.StartPosition = FormStartPosition.CenterParent;
            MainType.Show();
            MainType.BringToFront();
        }

        private void RbnBtnCheckList_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MacChkList.TopLevel = false;
            MacChkList.Parent = this.splitContainer1.Panel2;
            MacChkList.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MacChkList);
            MacChkList.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MacChkList.Width)) / 2), 0);
            MacChkList.WindowState = FormWindowState.Normal;
            MacChkList.StartPosition = FormStartPosition.CenterParent;
            MacChkList.Show();
            MacChkList.BringToFront();
        }

        private void RbnBtnMacChk_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MacChkListMap.TopLevel = false;
            MacChkListMap.Parent = this.splitContainer1.Panel2;
            MacChkListMap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MacChkListMap);
            MacChkListMap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MacChkListMap.Width)) / 2), 0);
            MacChkListMap.WindowState = FormWindowState.Normal;
            MacChkListMap.StartPosition = FormStartPosition.CenterParent;
            MacChkListMap.Show();
            MacChkListMap.BringToFront();
        }

        private void RbnBtnMacSpares_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Spare.TopLevel = false;
            Spare.Parent = this.splitContainer1.Panel2;
            Spare.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Spare);
            Spare.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Spare.Width)) / 2), 0);
            Spare.WindowState = FormWindowState.Normal;
            Spare.StartPosition = FormStartPosition.CenterParent;
            Spare.Show();
            Spare.BringToFront();
        }

        private void RbnBtnMainSch_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MainSch.TopLevel = false;
            MainSch.Parent = this.splitContainer1.Panel2;
            MainSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MainSch);
            MainSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MainSch.Width)) / 2), 0);
            MainSch.WindowState = FormWindowState.Normal;
            MainSch.StartPosition = FormStartPosition.CenterParent;
            MainSch.Show();
            MainSch.BringToFront();
        }

        private void RbnBtnBDReq_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BDReq.TopLevel = false;
            BDReq.Parent = this.splitContainer1.Panel2;
            BDReq.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BDReq);
            BDReq.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BDReq.Width)) / 2), 0);
            BDReq.WindowState = FormWindowState.Normal;
            BDReq.StartPosition = FormStartPosition.CenterParent;
            BDReq.Show();
            BDReq.BringToFront();
        }

        private void RbnBtnBDMain_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BDMain.TopLevel = false;
            BDMain.Parent = this.splitContainer1.Panel2;
            BDMain.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BDMain);
            BDMain.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BDMain.Width)) / 2), 0);
            BDMain.WindowState = FormWindowState.Normal;
            BDMain.StartPosition = FormStartPosition.CenterParent;
            BDMain.Show();
            BDMain.BringToFront();
        }

        private void RbnBtnMainSchConf_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MainSchConf.TopLevel = false;
            MainSchConf.Parent = this.splitContainer1.Panel2;
            MainSchConf.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MainSchConf);
            MainSchConf.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MainSchConf.Width)) / 2), 0);
            MainSchConf.WindowState = FormWindowState.Normal;
            MainSchConf.StartPosition = FormStartPosition.CenterParent;
            MainSchConf.Show();
            MainSchConf.BringToFront();
        }

        private void RbnBtnMainReason_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MReason.TopLevel = false;
            MReason.Parent = this.splitContainer1.Panel2;
            MReason.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MReason);
            MReason.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MReason.Width)) / 2), 0);
            MReason.WindowState = FormWindowState.Normal;
            MReason.StartPosition = FormStartPosition.CenterParent;
            MReason.Show();
            MReason.BringToFront();
        }

        private void RbtnMachineCard_Click(object sender, EventArgs e)
        {
            FrmMachineHistroyCard MachineHistroyCard = new FrmMachineHistroyCard();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MachineHistroyCard.TopLevel = false;
            MachineHistroyCard.Parent = this.splitContainer1.Panel2;
            MachineHistroyCard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MachineHistroyCard);
            MachineHistroyCard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MachineHistroyCard.Width)) / 2), 0);
            MachineHistroyCard.WindowState = FormWindowState.Normal;
            MachineHistroyCard.StartPosition = FormStartPosition.CenterParent;
            MachineHistroyCard.Show();
            MachineHistroyCard.BringToFront();
        }

        private void RbtnGraphicalRpt_Click(object sender, EventArgs e)
        {
            FrmGraphicalRpt GraphicalRpt = new FrmGraphicalRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GraphicalRpt.TopLevel = false;
            GraphicalRpt.Parent = this.splitContainer1.Panel2;
            GraphicalRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GraphicalRpt);
            GraphicalRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GraphicalRpt.Width)) / 2), 0);
            GraphicalRpt.WindowState = FormWindowState.Normal;
            GraphicalRpt.StartPosition = FormStartPosition.CenterParent;
            GraphicalRpt.Show();
            GraphicalRpt.BringToFront();
        }

        private void RbtnMaintenanceRbt_Click(object sender, EventArgs e)
        {
            FrmMaintenanceScheduleConfirmationReport MaintenanceScheduleConfirmationReport = new FrmMaintenanceScheduleConfirmationReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MaintenanceScheduleConfirmationReport.TopLevel = false;
            MaintenanceScheduleConfirmationReport.Parent = this.splitContainer1.Panel2;
            MaintenanceScheduleConfirmationReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaintenanceScheduleConfirmationReport);
            MaintenanceScheduleConfirmationReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaintenanceScheduleConfirmationReport.Width)) / 2), 0);
            MaintenanceScheduleConfirmationReport.WindowState = FormWindowState.Normal;
            MaintenanceScheduleConfirmationReport.StartPosition = FormStartPosition.CenterParent;
            MaintenanceScheduleConfirmationReport.Show();
            MaintenanceScheduleConfirmationReport.BringToFront();
        }

        private void RbtnMaintenanceHistory_Click(object sender, EventArgs e)
        {

            FrmMaintainenceHistory MaintainenceHistoryRpt = new FrmMaintainenceHistory();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MaintainenceHistoryRpt.TopLevel = false;
            MaintainenceHistoryRpt.Parent = this.splitContainer1.Panel2;
            MaintainenceHistoryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaintainenceHistoryRpt);
            MaintainenceHistoryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaintainenceHistoryRpt.Width)) / 2), 0);
            MaintainenceHistoryRpt.WindowState = FormWindowState.Normal;
            MaintainenceHistoryRpt.StartPosition = FormStartPosition.CenterParent;
            MaintainenceHistoryRpt.Show();
            MaintainenceHistoryRpt.BringToFront();
        }

        private void RbtnMaintenanceItemList_Click(object sender, EventArgs e)
        {
            FrmMaintanenceItemList MaintanenceItemListRpt = new FrmMaintanenceItemList();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MaintanenceItemListRpt.TopLevel = false;
            MaintanenceItemListRpt.Parent = this.splitContainer1.Panel2;
            MaintanenceItemListRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaintanenceItemListRpt);
            MaintanenceItemListRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaintanenceItemListRpt.Width)) / 2), 0);
            MaintanenceItemListRpt.WindowState = FormWindowState.Normal;
            MaintanenceItemListRpt.StartPosition = FormStartPosition.CenterParent;
            MaintanenceItemListRpt.Show();
            MaintanenceItemListRpt.BringToFront();
        }

        private void RbtnMaintenanceItem_Click(object sender, EventArgs e)
        {
            FrmMaintanenceItem MaintanenceItem = new FrmMaintanenceItem();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MaintanenceItem.TopLevel = false;
            MaintanenceItem.Parent = this.splitContainer1.Panel2;
            MaintanenceItem.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaintanenceItem);
            MaintanenceItem.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaintanenceItem.Width)) / 2), 0);
            MaintanenceItem.WindowState = FormWindowState.Normal;
            MaintanenceItem.StartPosition = FormStartPosition.CenterParent;
            MaintanenceItem.Show();
            MaintanenceItem.BringToFront();
        }

        private void RbtnAssignmentConf_Click(object sender, EventArgs e)
        {
            FrmAssignmentConfirmation AssignmentConfirmation = new FrmAssignmentConfirmation();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AssignmentConfirmation.TopLevel = false;
            AssignmentConfirmation.Parent = this.splitContainer1.Panel2;
            AssignmentConfirmation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AssignmentConfirmation);
            AssignmentConfirmation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AssignmentConfirmation.Width)) / 2), 0);
            AssignmentConfirmation.WindowState = FormWindowState.Normal;
            AssignmentConfirmation.StartPosition = FormStartPosition.CenterParent;
            AssignmentConfirmation.Show();
            AssignmentConfirmation.BringToFront();
        }

        private void RbtnEmployeeAssingn_Click(object sender, EventArgs e)
        {
            FrmEmployeeAssigning EmployeeAssigning = new FrmEmployeeAssigning();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            EmployeeAssigning.TopLevel = false;
            EmployeeAssigning.Parent = this.splitContainer1.Panel2;
            EmployeeAssigning.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmployeeAssigning);
            EmployeeAssigning.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmployeeAssigning.Width)) / 2), 0);
            EmployeeAssigning.WindowState = FormWindowState.Normal;
            EmployeeAssigning.StartPosition = FormStartPosition.CenterParent;
            EmployeeAssigning.Show();
            EmployeeAssigning.BringToFront();
        }

        private void RbtnMaintenanceSchedule_Click(object sender, EventArgs e)
        {
            FrmMaintenanceSch MaintenanceSch = new FrmMaintenanceSch();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MaintenanceSch.TopLevel = false;
            MaintenanceSch.Parent = this.splitContainer1.Panel2;
            MaintenanceSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaintenanceSch);
            MaintenanceSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaintenanceSch.Width)) / 2), 0);
            MaintenanceSch.WindowState = FormWindowState.Normal;
            MaintenanceSch.StartPosition = FormStartPosition.CenterParent;
            MaintenanceSch.Show();
            MaintenanceSch.BringToFront();
        }

        private void RbtnChkList_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            // ReportAssign("ProdGRN", "Tbl_ProductionGrnHd", "Reports//ProductionGrn.rpt", "LocationCode", "Location Code", "Reports//ProductionGrn.rpt", "", "", 0, "ProductionGrnDate", 0, 1, 0, "ProductionGrnNo", "Production GRN No", "", "", 0, "Production GRN", 1);
            ReportAssign("MaintainenceCheckList", "tbl_macchkhd", "Reports\\MaintainenceChkListWeekly.rpt", "ItemCode", "Item code", "Reports\\MaintainenceChkListWeekly.rpt", "", "", 0, "EntryDate", 0, 0, 0, "", "", "", "", 0, "Check List", 0);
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

        private void RbtnSpareRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("ServicePORpt", "Tbl_ServicePOHd", "Reports\\ServicePoTrans.rpt", "ServicePoNo", "Service Purchase Order No", "Reports\\ServicePoTrans.rpt", "ServicePoDate", "Purchase Order Date", 0, "ServicePoDate", 0, 0, 0, "", "", "", "", 0, "Service Purchase Order", 1, "Accyear");
            ReportAssign("MasterCriticalSparesRpts", "Tbl_MaintainMachineHd", "Reports//MasterCriticalSparesRpts.rpt", "ItemCode", "Machine Code", "Reports//MasterCriticalSparesRpts.rpt", "ItemName", "Machine Name", 0, "", 0, 0, 0, "itemcode", "Machine Code ", "", "", 0, "Master Of Critial Spares", 0);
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

        private void RbtnPreventRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("ServicePORpt", "Tbl_ServicePOHd", "Reports\\ServicePoTrans.rpt", "ServicePoNo", "Service Purchase Order No", "Reports\\ServicePoTrans.rpt", "ServicePoDate", "Purchase Order Date0, "ServicePoDate", 0, 0, 0, "", "", "", "", 0, "Service Purchase Order", 1, "Accyear");
            ReportAssign("PrevMaintenanceConRpt", "Tbl_AssignconfHd", "Reports//PrevMaintenanceConRpt.rpt", "TransactionNo", "Transaction No ", "Reports//PrevMaintenanceConRpt.rpt", "TransactionDate", "Transaction Date", 0, "", 0, 0, 0, "TransactionNo", "Transaction No ", "", "", 0, "Prevent maintenance Check list", 0);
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

        private void splitContainer1_Panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void RbtnMaintainanceAvailability_Click(object sender, EventArgs e)
        {
            FrmMaintanenceBreakdown MaintenanceSch = new FrmMaintanenceBreakdown();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MaintenanceSch.TopLevel = false;
            MaintenanceSch.Parent = this.splitContainer1.Panel2;
            MaintenanceSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaintenanceSch);
            MaintenanceSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaintenanceSch.Width)) / 2), 0);
            MaintenanceSch.WindowState = FormWindowState.Normal;
            MaintenanceSch.StartPosition = FormStartPosition.CenterParent;
            MaintenanceSch.Show();
            MaintenanceSch.BringToFront();
        }

        private void RbtnOEEREPORT_Click(object sender, EventArgs e)
        {
            FrmOEEReport OEEReport = new FrmOEEReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            OEEReport.TopLevel = false;
            OEEReport.Parent = this.splitContainer1.Panel2;
            OEEReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OEEReport);
            OEEReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OEEReport.Width)) / 2), 0);
            OEEReport.WindowState = FormWindowState.Normal;
            OEEReport.Show();
            OEEReport.BringToFront();
        }

        private void RbtnMainSch1_Click(object sender, EventArgs e)
        {
            FrmMaintenanceSchNew MainSchNew = new FrmMaintenanceSchNew();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MainSchNew.TopLevel = false;
            MainSchNew.Parent = this.splitContainer1.Panel2;
            MainSchNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MainSchNew);
            MainSchNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MainSchNew.Width)) / 2), 0);
            MainSchNew.WindowState = FormWindowState.Normal;
            MainSchNew.Show();
            MainSchNew.BringToFront();
        }

       

        private void RbtnMainPlanConfir_Click(object sender, EventArgs e)
        {
            FrmMaintenancePlanConfirmation MPC = new FrmMaintenancePlanConfirmation();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MPC.TopLevel = false;
            MPC.Parent = this.splitContainer1.Panel2;
            MPC.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MPC);
            MPC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MPC.Width)) / 2), 0);
            MPC.WindowState = FormWindowState.Normal;
            MPC.Show();
            MPC.BringToFront();
        }

        private void RbtnMetarReading_Click(object sender, EventArgs e)
        {
            FrmMeterReadingdetails MetarReading = new FrmMeterReadingdetails();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MetarReading.TopLevel = false;
            MetarReading.Parent = this.splitContainer1.Panel2;
            MetarReading.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MetarReading);
            MetarReading.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MetarReading.Width)) / 2), 0);
            MetarReading.WindowState = FormWindowState.Normal;
            MetarReading.Show();
            MetarReading.BringToFront();
        }

        private void RbtnAvailableMtbf_Click(object sender, EventArgs e)
        {
            FrmAvailableMaintenanceMTBF MTBF = new FrmAvailableMaintenanceMTBF();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MTBF.TopLevel = false;
            MTBF.Parent = this.splitContainer1.Panel2;
            MTBF.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MTBF);
            MTBF.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MTBF.Width)) / 2), 0);
            MTBF.WindowState = FormWindowState.Normal;
            MTBF.Show();
            MTBF.BringToFront();
        }

        private void RbtnMtbrTarget_Click(object sender, EventArgs e)
        {
            FrmProductionTarget MTTR = new FrmProductionTarget();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MTTR.TopLevel = false;
            MTTR.Parent = this.splitContainer1.Panel2;
            MTTR.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MTTR);
            MTTR.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MTTR.Width)) / 2), 0);
            MTTR.WindowState = FormWindowState.Normal;
            MTTR.Show();
            MTTR.BringToFront();
        }

        private void RbtnMeterRedingReport_Click(object sender, EventArgs e)
        {
            FrmMeterReadingReport MetarReadingRptRpt = new FrmMeterReadingReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MetarReadingRptRpt.TopLevel = false;
            MetarReadingRptRpt.Parent = this.splitContainer1.Panel2;
            MetarReadingRptRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MetarReadingRptRpt);
            MetarReadingRptRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MetarReadingRptRpt.Width)) / 2), 0);
            MetarReadingRptRpt.WindowState = FormWindowState.Normal;
            MetarReadingRptRpt.Show();
            MetarReadingRptRpt.BringToFront();
        }

        private void RbtnBreakDownSummary_Click(object sender, EventArgs e)
        {
            FrmBreakDownReport MetarReadingRptRpt = new FrmBreakDownReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MetarReadingRptRpt.TopLevel = false;
            MetarReadingRptRpt.Parent = this.splitContainer1.Panel2;
            MetarReadingRptRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MetarReadingRptRpt);
            MetarReadingRptRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MetarReadingRptRpt.Width)) / 2), 0);
            MetarReadingRptRpt.WindowState = FormWindowState.Normal;
            MetarReadingRptRpt.Show();
            MetarReadingRptRpt.BringToFront();
        }

        private void RbtnMTBFDetails_Click(object sender, EventArgs e)
        {

            FrmMTBFReport MTBFReport = new FrmMTBFReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MTBFReport.TopLevel = false;
            MTBFReport.Parent = this.splitContainer1.Panel2;
            MTBFReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MTBFReport);
            MTBFReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MTBFReport.Width)) / 2), 0);
            MTBFReport.WindowState = FormWindowState.Normal;
            MTBFReport.Show();
            MTBFReport.BringToFront();
        }

        private void RbtnUpTimeDEtails_Click(object sender, EventArgs e)
        {
            FrmUpTimeReport UploadTime = new FrmUpTimeReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            UploadTime.TopLevel = false;
            UploadTime.Parent = this.splitContainer1.Panel2;
            UploadTime.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(UploadTime);
            UploadTime.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(UploadTime.Width)) / 2), 0);
            UploadTime.WindowState = FormWindowState.Normal;
            UploadTime.Show();
            UploadTime.BringToFront();
        }

        private void RbtnMacBrkDownMainAcknowledge_Click(object sender, EventArgs e)
        {
            FrmMacBrkDownMainAcknowledge MacBrkDownMainAcknowledge = new FrmMacBrkDownMainAcknowledge();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MacBrkDownMainAcknowledge.TopLevel = false;
            MacBrkDownMainAcknowledge.Parent = this.splitContainer1.Panel2;
            MacBrkDownMainAcknowledge.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MacBrkDownMainAcknowledge);
            MacBrkDownMainAcknowledge.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MacBrkDownMainAcknowledge.Width)) / 2), 0);
            MacBrkDownMainAcknowledge.WindowState = FormWindowState.Normal;
            MacBrkDownMainAcknowledge.Show();
            MacBrkDownMainAcknowledge.BringToFront();
        }

        private void RbtnBreakDwn_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("BreakDownReport", "Tbl_MacBrDownRequestHd", "Reports//BreakDown.rpt", "EntryNo", "Entry No", "Reports//BreakDown.rpt", "EntryDate", "Entry Date", 0, "EntryDate", 0, 1, 0, "", "", "", "", 0, "BreakDown", 1);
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

        private void RbtnRptMaintance_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("BreakDownMaintanceRpt", "Tbl_MBDMaintainanceHD", "Reports//BreakDownMaintanence.rpt", "EntryNo", "Entry No", "Reports//BreakDownMaintanence.rpt", "EntryDate", "Entry Date", 0, "EntryDate", 0, 1, 0, "", "", "", "", 0, "BreakDown Maintainence", 1);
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

        private void RbtnMachineBreakdown_Click(object sender, EventArgs e)
        {
            //FrmMachineBreakDownRpt MacBrkDownMainAcknowledge = new FrmMachineBreakDownRpt();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //MacBrkDownMainAcknowledge.TopLevel = false;
            //MacBrkDownMainAcknowledge.Parent = this.splitContainer1.Panel2;
            //MacBrkDownMainAcknowledge.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(MacBrkDownMainAcknowledge);
            //MacBrkDownMainAcknowledge.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MacBrkDownMainAcknowledge.Width)) / 2), 0);
            //MacBrkDownMainAcknowledge.WindowState = FormWindowState.Normal;
            //MacBrkDownMainAcknowledge.Show();
            //MacBrkDownMainAcknowledge.BringToFront();
            
        }

        private void RbtnMeterReadingC_Click(object sender, EventArgs e)
        {
            FrmMeterReadingRateUpdate MacBrkDownMainAcknowledge = new FrmMeterReadingRateUpdate();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MacBrkDownMainAcknowledge.TopLevel = false;
            MacBrkDownMainAcknowledge.Parent = this.splitContainer1.Panel2;
            MacBrkDownMainAcknowledge.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MacBrkDownMainAcknowledge);
            MacBrkDownMainAcknowledge.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MacBrkDownMainAcknowledge.Width)) / 2), 0);
            MacBrkDownMainAcknowledge.WindowState = FormWindowState.Normal;
            MacBrkDownMainAcknowledge.Show();
            MacBrkDownMainAcknowledge.BringToFront();
        }

         
    }
}
