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
    public partial class FrmTrainingMDInew : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        //multiple forms
        FrmNonWorkingSaturday NonWorkingSaturday = new FrmNonWorkingSaturday();
        FrmMobileDeduction mobilededuct = new FrmMobileDeduction();
        FrmFandFSett FinalSettle = new FrmFandFSett();
        FrmContractWorker ContractWork = new FrmContractWorker();
        
        FrmRepNew RepNew = new FrmRepNew();
        FrmLoanRequest loanrequest = new FrmLoanRequest();
          
        //Reports//
       
        //Reports//
     
      
     
     
     

       
        FrmEmployeeType EmpType = new FrmEmployeeType();
        public FrmTrainingMDInew()
        {
            InitializeComponent();
        }
        private void ControlsMin()
        {
            ContractWork.Hide();
            RepNew.Hide();
            loanrequest.Hide();
            
            NonWorkingSaturday.Hide();
            
            //AttendanceEntry.Hide();
          
           // ApprovalChange.Hide();
            EmpType.Hide();
          
            //Conditions.Hide();
           
            mobilededuct.Hide();
          
           
          
          
            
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

        private void FrmTrainingMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "TRAINING -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnPayroll.Height - 5);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }

            calLoad();
           
        }
        private void calLoad()
        {
            //FrmScheduleCalendar QP = new FrmScheduleCalendar();
            //ControlsMin();
            //panel2.Parent = this.splitContainer1.Panel2;
            //panel2.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(panel2);
            splitContainer1.Panel2.Controls.Add(panel1);
            panel2.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(panel2.Width))), 0);
            panel2.Show();
            panel2.BringToFront();

            label1.Text = String.Format("{0:MMMM}", DateTime.Now);
            label2.Text = String.Format("{0:yyyy}", DateTime.Now);
            Process(label1.Text, label2.Text);
            MdlAuto.year = label2.Text;
            MdlAuto.Month = label1.Text;

            DataTable dt = new DataTable();
            dt = BL.SelectScheduleCalendar("PlanDetails", MdlAuto.Month, MdlAuto.year, "");
            if (dt.Rows.Count > 0)
            {
                ////FrmActualPrograms QP1 = new FrmActualPrograms();
                //ControlsMin();
                ////splitContainer1.Panel2.Controls.Clear();
                //QP1.TopLevel = false;
                //QP1.Parent = this.splitContainer1.Panel2;
                //QP1.Dock = DockStyle.None;
                //splitContainer1.Panel2.Controls.Add(QP1);
                ////QP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QP.Width))), 0);
                //QP1.WindowState = FormWindowState.Normal;
                //QP1.StartPosition = FormStartPosition.Manual;
                //QP1.Show();
                //QP1.BringToFront();
                panel1.Visible = true;
                //ControlsMin();
                //panel1.Parent = this.splitContainer1.Panel2;
                //panel1.Dock = DockStyle.None;
                
                //QP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QP.Width))), 0);
                //panel1.Show();
                //panel1.BringToFront();
                FlxActual.DataSource = null;
                FlxActual.DataSource = dt;
                FlxActual.AllowEditing = false;

            }
        }
       

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnPayroll.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnPayroll.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnPayroll.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnPayroll.Tabs[i].Groups[0].Items[j].Visible = false;

                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnPrintRpt1")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnPrintRpt1);
                        }
                        else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSTraining")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSTraining);
                        }
                        else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSlevelEval")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSlevelEval);
                        }
                        else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSTrainingEval")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSTrainingEval);
                        }
                        //else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLevelDetails1")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnLevelDetails1);
                        //}
                       
                    }
                    else if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnPayroll.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Training", "");
            for (int i = 0; i <= RbnPayroll.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnPayroll.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnPayroll.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnPayroll.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {

                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnPrintRpt1")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnPrintRpt1, Dt);
                        }
                        else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSTraining")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSTraining, Dt);
                        }
                        else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSlevelEval")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSlevelEval, Dt);
                        }
                        else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSTrainingEval")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSTrainingEval, Dt);
                        }
                        
                        //else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnSkillDetails")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnSkillDetails, Dt);
                        //}
                        //else if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLevelDetails1")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnLevelDetails1, Dt);
                        //}

                    }
                    else if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnPayroll.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }
        }

        private void FrmTrainingMDInew_FormClosing(object sender, FormClosingEventArgs e)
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
                for (int i = 0; i <= RbnPayroll .Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnPayroll.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnPayroll.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                        {
                            try
                            {
                                string name = RbnPayroll.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnPayroll.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                                //MessageBox.Show(ex.Message.ToString());
                                //Do Nothing
                            }
                        }
                    }
                    for (int j = 0; j <= RbnPayroll.Tabs[i].Groups[1].Items.Count - 1; j++)
                    {
                        if (RbnPayroll.Tabs[i].Groups[1].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnPayroll.Tabs[i].Groups[1].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                        {
                            try
                            {
                                string name = RbnPayroll.Tabs[i].Groups[1].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnPayroll.Tabs[i].Groups[1].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                                //MessageBox.Show(ex.Message.ToString());
                                //Do Nothing
                            }
                        }
                    }
                    for (int j = 0; j <= RbnPayroll.Tabs[i].Groups[2].Items.Count - 1; j++)
                    {
                        if (RbnPayroll.Tabs[i].Groups[2].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnPayroll.Tabs[i].Groups[2].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                        {
                            try
                            {
                                string name = RbnPayroll.Tabs[i].Groups[2].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnPayroll.Tabs[i].Groups[2].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                                //MessageBox.Show(ex.Message.ToString());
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

        private void RbtnGrade_Click(object sender, EventArgs e)
        {

            FrmGradeMaster Grade = new FrmGradeMaster();
          splitContainer1.Panel2.Controls.Clear();
            Grade.TopLevel = false;
            Grade.Parent = this.splitContainer1.Panel2;
            Grade.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Grade);
            Grade.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Grade.Width)) / 2), 0);
            Grade.WindowState = FormWindowState.Normal;
            Grade.StartPosition = FormStartPosition.CenterParent;
            Grade.Show();
            Grade.BringToFront();
        }

        private void RbtnDivision_Click(object sender, EventArgs e)
        {
            FrmDivision DivisionMaster = new FrmDivision();
          splitContainer1.Panel2.Controls.Clear();
            DivisionMaster.TopLevel = false;
            DivisionMaster.Parent = this.splitContainer1.Panel2;
            DivisionMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DivisionMaster);
            DivisionMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DivisionMaster.Width)) / 2), 0);
            DivisionMaster.WindowState = FormWindowState.Normal;
            DivisionMaster.StartPosition = FormStartPosition.CenterParent;
            DivisionMaster.Show();
            DivisionMaster.BringToFront();
        }

        private void RbtnDepartment_Click(object sender, EventArgs e)
        {

            FrmDepartment Department = new FrmDepartment(); ;
          splitContainer1.Panel2.Controls.Clear();
            Department.TopLevel = false;
            Department.Parent = this.splitContainer1.Panel2;
            Department.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Department);
            Department.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Department.Width)) / 2), 0);
            Department.WindowState = FormWindowState.Normal;
            Department.StartPosition = FormStartPosition.CenterParent;
            Department.Show();
            Department.BringToFront();
        }

        private void RbtnDesignation_Click(object sender, EventArgs e)
        {
            FrmDesignation Designation = new FrmDesignation();
          splitContainer1.Panel2.Controls.Clear();
            Designation.TopLevel = false;
            Designation.Parent = this.splitContainer1.Panel2;
            Designation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Designation);
            Designation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Designation.Width)) / 2), 0);
            Designation.WindowState = FormWindowState.Normal;
            Designation.StartPosition = FormStartPosition.CenterParent;
            Designation.Show();
            Designation.BringToFront();
        }

        private void RbtnEmployeeType_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            EmpType.TopLevel = false;
            EmpType.Parent = this.splitContainer1.Panel2;
            EmpType.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmpType);
            EmpType.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmpType.Width)) / 2), 0);
            EmpType.WindowState = FormWindowState.Normal;
            EmpType.StartPosition = FormStartPosition.CenterParent;
            EmpType.Show();
            EmpType.BringToFront();
        }

       

        private void RbtnNonWorkingSaturday_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            NonWorkingSaturday.TopLevel = false;
            NonWorkingSaturday.Parent = this.splitContainer1.Panel2;
            NonWorkingSaturday.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NonWorkingSaturday);
            NonWorkingSaturday.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NonWorkingSaturday.Width)) / 2), 0);
            NonWorkingSaturday.WindowState = FormWindowState.Normal;
            NonWorkingSaturday.StartPosition = FormStartPosition.CenterParent;
            NonWorkingSaturday.Show();
            NonWorkingSaturday.BringToFront();
        }



        private void RbtnLeaveSettings_Click(object sender, EventArgs e)
        {
            FrmLeaveSetting LeaveSetting = new FrmLeaveSetting();
          splitContainer1.Panel2.Controls.Clear();
            LeaveSetting.TopLevel = false;
            LeaveSetting.Parent = this.splitContainer1.Panel2;
            LeaveSetting.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveSetting);
            LeaveSetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveSetting.Width)) / 2), 0);
            LeaveSetting.WindowState = FormWindowState.Normal;
            LeaveSetting.StartPosition = FormStartPosition.CenterParent;
            LeaveSetting.Show();
            LeaveSetting.BringToFront();
        }


        private void RbtnApprovalMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            //ApprovalChange.TopLevel = false;
            //ApprovalChange.Parent = this.splitContainer1.Panel2;
            //ApprovalChange.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(ApprovalChange);
            //ApprovalChange.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ApprovalChange.Width)) / 2), 0);
            //ApprovalChange.WindowState = FormWindowState.Normal;
            //ApprovalChange.StartPosition = FormStartPosition.CenterParent;
            //ApprovalChange.Show();
            //ApprovalChange.BringToFront();
        }

        private void RbtnPayElement_Click(object sender, EventArgs e)
        {
            FrmPayElement PayElement = new FrmPayElement();
          splitContainer1.Panel2.Controls.Clear();
            PayElement.TopLevel = false;
            PayElement.Parent = this.splitContainer1.Panel2;
            PayElement.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PayElement);
            PayElement.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PayElement.Width)) / 2), 0);
            PayElement.WindowState = FormWindowState.Normal;
            PayElement.StartPosition = FormStartPosition.CenterParent;
            PayElement.Show();
            PayElement.BringToFront();
        }

        private void RbtnPaySlipOrder_Click(object sender, EventArgs e)
        {
            FrmPaySlipOrder PSOrder = new FrmPaySlipOrder();
          splitContainer1.Panel2.Controls.Clear();
            PSOrder.TopLevel = false;
            PSOrder.Parent = this.splitContainer1.Panel2;
            PSOrder.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PSOrder);
            PSOrder.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PSOrder.Width)) / 2), 0);
            PSOrder.WindowState = FormWindowState.Normal;
            PSOrder.StartPosition = FormStartPosition.CenterParent;
            PSOrder.Show();
            PSOrder.BringToFront();
        }

        private void RbtnElementCalculationFixing_Click(object sender, EventArgs e)
        {
            FrmElementCalcFix ElementCalcFix = new FrmElementCalcFix();
            
          splitContainer1.Panel2.Controls.Clear();
            ElementCalcFix.TopLevel = false;
            ElementCalcFix.Parent = this.splitContainer1.Panel2;
            ElementCalcFix.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ElementCalcFix);
            ElementCalcFix.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ElementCalcFix.Width)) / 2), 0);
            ElementCalcFix.WindowState = FormWindowState.Normal;
            ElementCalcFix.StartPosition = FormStartPosition.CenterParent;
            ElementCalcFix.Show();
            ElementCalcFix.BringToFront();
        }

        private void RbtnLeaveOpening_Click(object sender, EventArgs e)
        {

            FrmLeaveOpening LeaveOpening = new FrmLeaveOpening();
          splitContainer1.Panel2.Controls.Clear();
            LeaveOpening.TopLevel = false;
            LeaveOpening.Parent = this.splitContainer1.Panel2;
            LeaveOpening.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveOpening);
            LeaveOpening.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveOpening.Width)) / 2), 0);
            LeaveOpening.WindowState = FormWindowState.Normal;
            LeaveOpening.StartPosition = FormStartPosition.CenterParent;
            LeaveOpening.Show();
            LeaveOpening.BringToFront();
        }

        private void RbtnPayElementMapping_Click(object sender, EventArgs e)
        {
            FrmPayElementMapp PayElementMapp = new FrmPayElementMapp();
          splitContainer1.Panel2.Controls.Clear();
            PayElementMapp.TopLevel = false;
            PayElementMapp.Parent = this.splitContainer1.Panel2;
            PayElementMapp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PayElementMapp);
            PayElementMapp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PayElementMapp.Width)) / 2), 0);
            PayElementMapp.WindowState = FormWindowState.Normal;
            PayElementMapp.StartPosition = FormStartPosition.CenterParent;
            PayElementMapp.Show();
            PayElementMapp.BringToFront();
        }

        private void RbtnShift_Click(object sender, EventArgs e)
        {

            FrmShift Shift = new FrmShift();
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

        private void RbtnCondition_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            ////splitContainer1.Panel2.Controls.Clear();
            //Conditions.TopLevel = false;
            //Conditions.Parent = this.splitContainer1.Panel2;
            //Conditions.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Conditions);
            //Conditions.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Conditions.Width)) / 2), 0);
            //Conditions.WindowState = FormWindowState.Normal;
            //Conditions.StartPosition = FormStartPosition.CenterParent;
            //Conditions.Show();
            //Conditions.BringToFront();
        }

        private void RbtnElementCondition_Click(object sender, EventArgs e)
        {
            FrmElementCondition ElementCond = new FrmElementCondition();
          splitContainer1.Panel2.Controls.Clear();
            ElementCond.TopLevel = false;
            ElementCond.Parent = this.splitContainer1.Panel2;
            ElementCond.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ElementCond);
            ElementCond.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ElementCond.Width)) / 2), 0);
            ElementCond.WindowState = FormWindowState.Normal;
            ElementCond.StartPosition = FormStartPosition.CenterParent;
            ElementCond.Show();
            ElementCond.BringToFront();
        }

        private void RbtnMobileDetails_Click(object sender, EventArgs e)
        {
            FrmMobileDetails MobileDetails = new FrmMobileDetails();
          splitContainer1.Panel2.Controls.Clear();
            MobileDetails.TopLevel = false;
            MobileDetails.Parent = this.splitContainer1.Panel2;
            MobileDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MobileDetails);
            MobileDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MobileDetails.Width)) / 2), 0);
            MobileDetails.WindowState = FormWindowState.Normal;
            MobileDetails.StartPosition = FormStartPosition.CenterParent;
            MobileDetails.Show();
            MobileDetails.BringToFront();
        }

        private void RbtnAttendance_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            ////splitContainer1.Panel2.Controls.Clear();
            //AttendanceEntry.TopLevel = false;
            //AttendanceEntry.Parent = this.splitContainer1.Panel2;
            //AttendanceEntry.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(AttendanceEntry);
            //AttendanceEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AttendanceEntry.Width)) / 2), 0);
            //AttendanceEntry.WindowState = FormWindowState.Normal;
            //AttendanceEntry.StartPosition = FormStartPosition.CenterParent;
            //AttendanceEntry.Show();
            //AttendanceEntry.BringToFront();

            FrmAttendance Attendance = new FrmAttendance();
          splitContainer1.Panel2.Controls.Clear();
            Attendance.TopLevel = false;
            Attendance.Parent = this.splitContainer1.Panel2;
            Attendance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Attendance);
            Attendance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Attendance.Width)) / 2), 0);
            Attendance.WindowState = FormWindowState.Normal;
            Attendance.StartPosition = FormStartPosition.CenterParent;
            Attendance.Show();
            Attendance.BringToFront();
        }

        private void RbtnSalaryProcess_Click(object sender, EventArgs e)
        {
            FrmSalayProcess SalayProcess = new FrmSalayProcess();
          splitContainer1.Panel2.Controls.Clear();
            //SalayProcess.TopLevel = false;
            //SalayProcess.Parent = this.splitContainer1.Panel2;
            //SalayProcess.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(SalayProcess);
            //SalayProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalayProcess.Width)) / 2), 0);
            SalayProcess.WindowState = FormWindowState.Maximized;
            SalayProcess.StartPosition = FormStartPosition.CenterParent;
            SalayProcess.Show();
            SalayProcess.BringToFront();
        }

        private void RbtnLoanRequest_Click(object sender, EventArgs e)
        {

            FrmLoanRequest LoanRequest = new FrmLoanRequest();
       
          splitContainer1.Panel2.Controls.Clear();
            LoanRequest.TopLevel = false;
            LoanRequest.Parent = this.splitContainer1.Panel2;
            LoanRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LoanRequest);
            LoanRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LoanRequest.Width)) / 2), 0);
            LoanRequest.WindowState = FormWindowState.Normal;
            LoanRequest.StartPosition = FormStartPosition.CenterParent;
            LoanRequest.Show();
            LoanRequest.BringToFront();
        }

        private void RbtnLoanApproval_Click(object sender, EventArgs e)
        {
            FrmLoanApproval loanApproval = new FrmLoanApproval();
          splitContainer1.Panel2.Controls.Clear();
            loanApproval.TopLevel = false;
            loanApproval.Parent = this.splitContainer1.Panel2;
            loanApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(loanApproval);
            loanApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(loanApproval.Width)) / 2), 0);
            loanApproval.WindowState = FormWindowState.Normal;
            loanApproval.StartPosition = FormStartPosition.CenterParent;
            loanApproval.Show();
            loanApproval.BringToFront();
        }

        private void RbtnLoanSplitup_Click(object sender, EventArgs e)
        {
            FrmLoanSplitUp LoanSplitUp = new FrmLoanSplitUp();
          splitContainer1.Panel2.Controls.Clear();
            LoanSplitUp.TopLevel = false;
            LoanSplitUp.Parent = this.splitContainer1.Panel2;
            LoanSplitUp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LoanSplitUp);
            LoanSplitUp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LoanSplitUp.Width)) / 2), 0);
            LoanSplitUp.WindowState = FormWindowState.Normal;
            LoanSplitUp.StartPosition = FormStartPosition.CenterParent;
            LoanSplitUp.Show();
            LoanSplitUp.BringToFront();
        }

        private void RbtnLoanCalculation_Click(object sender, EventArgs e)
        {


            FrmLoanCalculation LoanCalculation = new FrmLoanCalculation();
          splitContainer1.Panel2.Controls.Clear();
            LoanCalculation.TopLevel = false;
            LoanCalculation.Parent = this.splitContainer1.Panel2;
            LoanCalculation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LoanCalculation);
            LoanCalculation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LoanCalculation.Width)) / 2), 0);
            LoanCalculation.WindowState = FormWindowState.Normal;
            LoanCalculation.StartPosition = FormStartPosition.CenterParent;
            LoanCalculation.Show();
            LoanCalculation.BringToFront();
        }

        private void RbtnLOPCalculation_Click(object sender, EventArgs e)
        {
            FrmLOPCalculation LOPCalculation = new FrmLOPCalculation();
          splitContainer1.Panel2.Controls.Clear();
            LOPCalculation.TopLevel = false;
            LOPCalculation.Parent = this.splitContainer1.Panel2;
            LOPCalculation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LOPCalculation);
            LOPCalculation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LOPCalculation.Width)) / 2), 0);
            LOPCalculation.WindowState = FormWindowState.Normal;
            LOPCalculation.StartPosition = FormStartPosition.CenterParent;
            LOPCalculation.Show();
            LOPCalculation.BringToFront();
        }

        private void RbtnApprovalChange_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            ////splitContainer1.Panel2.Controls.Clear();
            //ApprovalChange.TopLevel = false;
            //ApprovalChange.Parent = this.splitContainer1.Panel2;
            //ApprovalChange.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(ApprovalChange);
            //ApprovalChange.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ApprovalChange.Width)) / 2), 0);
            //ApprovalChange.WindowState = FormWindowState.Normal;
            //ApprovalChange.StartPosition = FormStartPosition.CenterParent;
            //ApprovalChange.Show();
            //ApprovalChange.BringToFront();
        }

        private void RbtnLeaveRequest_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnPermissionFrom_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnOTEstimation_Click(object sender, EventArgs e)
        {
            FrmOTEstimation OTEstimation = new FrmOTEstimation();
          splitContainer1.Panel2.Controls.Clear();
            OTEstimation.TopLevel = false;
            OTEstimation.Parent = this.splitContainer1.Panel2;
            OTEstimation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OTEstimation);
            OTEstimation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OTEstimation.Width)) / 2), 0);
            OTEstimation.WindowState = FormWindowState.Normal;
            OTEstimation.StartPosition = FormStartPosition.CenterParent;
            OTEstimation.Show();
            OTEstimation.BringToFront();
        }

        private void RbtnOTAllocation_Click(object sender, EventArgs e)
        {
            FrmOTAllocation OTAllocation = new FrmOTAllocation();
          splitContainer1.Panel2.Controls.Clear();
            OTAllocation.TopLevel = false;
            OTAllocation.Parent = this.splitContainer1.Panel2;
            OTAllocation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OTAllocation);
            OTAllocation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OTAllocation.Width)) / 2), 0);
            OTAllocation.WindowState = FormWindowState.Normal;
            OTAllocation.StartPosition = FormStartPosition.CenterParent;
            OTAllocation.Show();
            OTAllocation.BringToFront();
        }

        private void RbtnBattaUpdation_Click(object sender, EventArgs e)
        {
            FrmBataUpdations BataUpdate = new FrmBataUpdations();
          splitContainer1.Panel2.Controls.Clear();
            BataUpdate.TopLevel = false;
            BataUpdate.Parent = this.splitContainer1.Panel2;
            BataUpdate.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BataUpdate);
            BataUpdate.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BataUpdate.Width)) / 2), 0);
            BataUpdate.WindowState = FormWindowState.Normal;
            BataUpdate.StartPosition = FormStartPosition.CenterParent;
            BataUpdate.Show();
            BataUpdate.BringToFront();
        }

        private void RbtnMobileDedution_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            mobilededuct.TopLevel = false;
            mobilededuct.Parent = this.splitContainer1.Panel2;
            mobilededuct.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(mobilededuct);
            mobilededuct.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(mobilededuct.Width)) / 2), 0);
            mobilededuct.WindowState = FormWindowState.Normal;
            mobilededuct.StartPosition = FormStartPosition.CenterParent;
            mobilededuct.Show();
            mobilededuct.BringToFront();
        }

        private void RbtnBonusDetails_Click(object sender, EventArgs e)
        {
            FrmBonus Bonus = new FrmBonus();
          splitContainer1.Panel2.Controls.Clear();
            Bonus.TopLevel = false;
            Bonus.Parent = this.splitContainer1.Panel2;
            Bonus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Bonus);
            Bonus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Bonus.Width)) / 2), 0);
            Bonus.WindowState = FormWindowState.Normal;
            Bonus.StartPosition = FormStartPosition.CenterParent;
            Bonus.Show();
            Bonus.BringToFront();
        }

        private void RbtnReimbersementDetails_Click(object sender, EventArgs e)
        {
            FRmReimbrusement Reimbrusement = new FRmReimbrusement();
          splitContainer1.Panel2.Controls.Clear();
            Reimbrusement.TopLevel = false;
            Reimbrusement.Parent = this.splitContainer1.Panel2;
            Reimbrusement.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Reimbrusement);
            Reimbrusement.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Reimbrusement.Width)) / 2), 0);
            Reimbrusement.WindowState = FormWindowState.Normal;
            Reimbrusement.StartPosition = FormStartPosition.CenterParent;
            Reimbrusement.Show();
            Reimbrusement.BringToFront();
        }

        private void RbtnArrearDetails_Click(object sender, EventArgs e)
        {

            FrmArrearProcessNew Arrear = new FrmArrearProcessNew();
          splitContainer1.Panel2.Controls.Clear();
            Arrear.WindowState = FormWindowState.Normal;
            Arrear.StartPosition = FormStartPosition.CenterParent;
            Arrear.Show();
            Arrear.BringToFront();
        }

        private void RbtnPaySlip_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 0;
            FrmPaySlip PaySlip = new FrmPaySlip();
          splitContainer1.Panel2.Controls.Clear();
            PaySlip.TopLevel = false;
            PaySlip.Parent = this.splitContainer1.Panel2;
            PaySlip.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PaySlip);
            PaySlip.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PaySlip.Width)) / 2), 0);
            PaySlip.WindowState = FormWindowState.Normal;
            PaySlip.StartPosition = FormStartPosition.CenterParent;
            PaySlip.Show();
            PaySlip.BringToFront();
        }

        private void RbtnESIReport_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 0;
            FrmEsiRpt Esi = new FrmEsiRpt();
          splitContainer1.Panel2.Controls.Clear();
            Esi.TopLevel = false;
            Esi.Parent = this.splitContainer1.Panel2;
            Esi.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Esi);
            Esi.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Esi.Width)) / 2), 0);
            Esi.WindowState = FormWindowState.Normal;
            Esi.StartPosition = FormStartPosition.CenterParent;
            Esi.Show();
            Esi.BringToFront();
        }

        private void RbtnPFReport_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 0;
            FrmPFRpt PF = new FrmPFRpt();
            PF.Hide();
          splitContainer1.Panel2.Controls.Clear();
            PF.TopLevel = false;
            PF.Parent = this.splitContainer1.Panel2;
            PF.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PF);
            PF.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PF.Width)) / 2), 0);
            PF.WindowState = FormWindowState.Normal;
            PF.StartPosition = FormStartPosition.CenterParent;
            PF.Show();
            PF.BringToFront();
        }


        private void RbtnAttendanceDetails_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 0;
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();

            //ReportAssign("Attendance", "ViwEmployeeAttendanceDet", "Reports\\SubGrn.rpt", "SCGrnNo", "SubGrn No", "Reports\\SubGrn.rpt", "SCGrnDate", "SubGrn Date", 0, "SCGrnDate", 0, 0, 0, "", "", "", "", 0, "SubGrn", 1);

            ReportAssign("Attendance", "ViwEmployeeAttendanceDet", "Reports\\AttendanceDet.rpt", "EmployeeCode", "Employee Code", "Reports\\AttendanceDet.rpt", "", "", 0, "AttendanceDate", 0, 0, 0, "", "", "", "", 0, "Attendance Details", 1);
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


        private void RbtnEmployeeCategoey_Click(object sender, EventArgs e)
        {

            FrmEmployeeCategory EmpCategory = new FrmEmployeeCategory();
          splitContainer1.Panel2.Controls.Clear();
            EmpCategory.TopLevel = false;
            EmpCategory.Parent = this.splitContainer1.Panel2;
            EmpCategory.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmpCategory);
            EmpCategory.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmpCategory.Width)) / 2), 0);
            EmpCategory.WindowState = FormWindowState.Normal;
            EmpCategory.StartPosition = FormStartPosition.CenterParent;
            EmpCategory.Show();
            EmpCategory.BringToFront();
        }

        private void RbtnEmployee_Click_1(object sender, EventArgs e)
        {
            FrmEmployee Employee = new FrmEmployee();
          splitContainer1.Panel2.Controls.Clear();
            Employee.TopLevel = false;
            Employee.Parent = this.splitContainer1.Panel2;
            Employee.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Employee);
            Employee.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Employee.Width)) / 2), 0);
            Employee.WindowState = FormWindowState.Normal;
            Employee.StartPosition = FormStartPosition.CenterParent;
            Employee.Show();
            Employee.BringToFront();
        }

        private void RbtnEmployeeType_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            EmpType.TopLevel = false;
            EmpType.Parent = this.splitContainer1.Panel2;
            EmpType.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmpType);
            EmpType.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmpType.Width)) / 2), 0);
            EmpType.WindowState = FormWindowState.Normal;
            EmpType.StartPosition = FormStartPosition.CenterParent;
            EmpType.Show();
            EmpType.BringToFront();
        }

        private void RbtnNonWorkingSatureday_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            NonWorkingSaturday.TopLevel = false;
            NonWorkingSaturday.Parent = this.splitContainer1.Panel2;
            NonWorkingSaturday.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NonWorkingSaturday);
            NonWorkingSaturday.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NonWorkingSaturday.Width)) / 2), 0);
            NonWorkingSaturday.WindowState = FormWindowState.Normal;
            NonWorkingSaturday.StartPosition = FormStartPosition.CenterParent;
            NonWorkingSaturday.Show();
            NonWorkingSaturday.BringToFront();
        }

        private void rbnbtnPTRpt_Click(object sender, EventArgs e)
        {
            PTReport PTRpt = new PTReport();
          splitContainer1.Panel2.Controls.Clear();
            PTRpt.TopLevel = false;
            PTRpt.Parent = this.splitContainer1.Panel2;
            PTRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PTRpt);
            PTRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PTRpt.Width)) / 2), 0);
            PTRpt.WindowState = FormWindowState.Normal;
            PTRpt.StartPosition = FormStartPosition.CenterParent;
            PTRpt.Show();
            PTRpt.BringToFront();
        }

        private void rbnbtnPunchRpt_Click(object sender, EventArgs e)
        {
            PunchReport Punch = new PunchReport();
          splitContainer1.Panel2.Controls.Clear();
            Punch.TopLevel = false;
            Punch.Parent = this.splitContainer1.Panel2;
            Punch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Punch);
            Punch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Punch.Width)) / 2), 0);
            Punch.WindowState = FormWindowState.Normal;
            Punch.StartPosition = FormStartPosition.CenterParent;
            Punch.Show();
            Punch.BringToFront();
        }

        private void RbnbtnSalaryProcess_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 0;
            SalaryProcessRpt SalRpt = new SalaryProcessRpt();
          splitContainer1.Panel2.Controls.Clear();
            SalRpt.TopLevel = false;
            SalRpt.Parent = this.splitContainer1.Panel2;
            SalRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalRpt);
            SalRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalRpt.Width)) / 2), 0);
            SalRpt.WindowState = FormWindowState.Normal;
            SalRpt.StartPosition = FormStartPosition.CenterParent;
            SalRpt.Show();
            SalRpt.BringToFront();
        }

        private void RbtnLoan_Click(object sender, EventArgs e)
        {

        }

        private void RbnBtnEmpCtc_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("EmpCTC", "Tbl_PayElementMapHt", "Reports\\EmployeeCTC.rpt", "EmployeeCode", "Employee Code", "Reports\\EmployeeCTC.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Employee CTC Report", 0);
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

        private void RbnBtnSalSta_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SalaryTransferBank", "Tbl_EmployeeMaster", "Reports\\SalaryTransferBank.rpt", "BankName", "Bank Name", "Reports\\SalaryTransferBank.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Salary Transfer Bank", 0);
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

        private void RbtnBtnFrm10_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Form10C", "Tbl_EmployeeMaster", "Reports\\Form10C.rpt", "EmployeeCode", "Employee Code", "Reports\\Form10C.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Form 10C", 0);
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

        private void RbnBtnFrm13_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Form13", "Tbl_EmployeeMaster", "Reports\\Form13.rpt", "EmployeeCode", "Employee Code", "Reports\\Form13.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Form 13", 0);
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

        private void RbnBtnFrm9_Click(object sender, EventArgs e)
        {
            
        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            FrmLabourWelfare LWF = new FrmLabourWelfare();
            LWF.Hide();
          splitContainer1.Panel2.Controls.Clear();
            LWF.TopLevel = false;
            LWF.Parent = this.splitContainer1.Panel2;
            LWF.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LWF);
            LWF.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LWF.Width)) / 2), 0);
            LWF.WindowState = FormWindowState.Normal;
            LWF.StartPosition = FormStartPosition.CenterParent;
            LWF.Show();
            LWF.BringToFront();
        }

       

        private void RbnBtnResigFrm_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnBtnRsigApp_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnBtnFandF_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnForm9_Click(object sender, EventArgs e)
        {
            Form9Rpt Form9 = new Form9Rpt();
          splitContainer1.Panel2.Controls.Clear();
            Form9.TopLevel = false;
            Form9.Parent = this.splitContainer1.Panel2;
            Form9.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Form9);
            Form9.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Form9.Width)) / 2), 0);
            Form9.WindowState = FormWindowState.Normal;
            Form9.StartPosition = FormStartPosition.CenterParent;
            Form9.Show();
            Form9.BringToFront();
        }

        private void RbnBtnForm25_Click(object sender, EventArgs e)
        {
           
        }

        private void RBnBtnLta_Click(object sender, EventArgs e)
        {
            FrmLTAReimbrusement LTA = new FrmLTAReimbrusement();
          splitContainer1.Panel2.Controls.Clear();
            LTA.TopLevel = false;
            LTA.Parent = this.splitContainer1.Panel2;
            LTA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LTA);
            LTA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LTA.Width)) / 2), 0);
            LTA.WindowState = FormWindowState.Normal;
            LTA.StartPosition = FormStartPosition.CenterParent;
            LTA.Show();
            LTA.BringToFront();

        }

        private void RbnBtnForm19_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Form19", "Tbl_EmployeeMaster", "Reports\\PFForm19.rpt", "EmployeeCode", "Employee Code", "Reports\\PFForm19.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Form 19", 0);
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

        private void RbnBtnform13_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Form13", "Tbl_EmployeeMaster", "Reports\\Form13.rpt", "EmployeeCode", "Employee Code", "Reports\\Form13.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Form 13", 0);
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

        private void RbnBtnForm15_Click(object sender, EventArgs e)
        {

        }

        private void rbnBtnForm25_Click(object sender, EventArgs e)
        {
            Form25Rpt Form25 = new Form25Rpt();
            Form25.Hide();
          splitContainer1.Panel2.Controls.Clear();
            Form25.TopLevel = false;
            Form25.Parent = this.splitContainer1.Panel2;
            Form25.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Form25);
            Form25.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Form25.Width)) / 2), 0);
            Form25.WindowState = FormWindowState.Normal;
            Form25.StartPosition = FormStartPosition.CenterParent;
            Form25.Show();
            Form25.BringToFront();
        }

        private void RbnBtnFrom10C_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Form10C", "Tbl_EmployeeMaster", "Reports\\Form10C.rpt", "EmployeeCode", "Employee Code", "Reports\\Form10C.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Form 10C", 0);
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

        private void rbnBtnFormD_Click(object sender, EventArgs e)
        {
            FormDRpt FormD = new FormDRpt(); 
          splitContainer1.Panel2.Controls.Clear();
            FormD.TopLevel = false;
            FormD.Parent = this.splitContainer1.Panel2;
            FormD.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FormD);
            FormD.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FormD.Width)) / 2), 0);
            FormD.WindowState = FormWindowState.Normal;
            FormD.StartPosition = FormStartPosition.CenterParent;
            FormD.Show();
            FormD.BringToFront();
        }

        private void RbnBtnWages_Click(object sender, EventArgs e)
        {
            FrmWagesRegister WagesReg = new FrmWagesRegister();   
          splitContainer1.Panel2.Controls.Clear();
            WagesReg.TopLevel = false;
            WagesReg.Parent = this.splitContainer1.Panel2;
            WagesReg.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WagesReg);
            WagesReg.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WagesReg.Width)) / 2), 0);
            WagesReg.WindowState = FormWindowState.Normal;
            WagesReg.StartPosition = FormStartPosition.CenterParent;
            WagesReg.Show();
            WagesReg.BringToFront();
        }

        private void RbnBtnForm1_Click(object sender, EventArgs e)
        {

            FrmRegOfWorkmen RWM = new FrmRegOfWorkmen();
          splitContainer1.Panel2.Controls.Clear();
            RWM.TopLevel = false;
            RWM.Parent = this.splitContainer1.Panel2;
            RWM.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RWM);
            RWM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RWM.Width)) / 2), 0);
            RWM.WindowState = FormWindowState.Normal;
            RWM.StartPosition = FormStartPosition.CenterParent;
            RWM.Show();
            RWM.BringToFront();

        }

    
        private void RbtnContractWorker_Click(object sender, EventArgs e)
        {
            ContractWork.Hide();
          splitContainer1.Panel2.Controls.Clear();
            ContractWork.TopLevel = false;
            ContractWork.Parent = this.splitContainer1.Panel2;
            ContractWork.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ContractWork);
            ContractWork.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ContractWork.Width)) / 2), 0);
            ContractWork.WindowState = FormWindowState.Normal;
            ContractWork.StartPosition = FormStartPosition.CenterParent;
            ContractWork.Show();
            ContractWork.BringToFront();  
        }

        private void rbnbtnEmpLocMap_Click(object sender, EventArgs e)
        {
           // ContractWork.Hide();
            FrmEmpLocMap EmpLocMap = new FrmEmpLocMap();
          splitContainer1.Panel2.Controls.Clear();
            EmpLocMap.TopLevel = false;
            EmpLocMap.Parent = this.splitContainer1.Panel2;
            EmpLocMap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmpLocMap);
            EmpLocMap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmpLocMap.Width)) / 2), 0);
            EmpLocMap.WindowState = FormWindowState.Normal;
            EmpLocMap.StartPosition = FormStartPosition.CenterParent;
            EmpLocMap.Show();
            EmpLocMap.BringToFront();  
        }

        private void RbnBtnEmpJoinDet_Click(object sender, EventArgs e)
        {

           
        }

        private void RbnBtnEmpBirthDet_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnLeaveCalendar_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnBtnBonusDet_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnLeaveCalendar_Click(object sender, EventArgs e)
        {
            FrmLeaveCalender LeaveCalender = new FrmLeaveCalender();
          splitContainer1.Panel2.Controls.Clear();
            LeaveCalender.TopLevel = false;
            LeaveCalender.Parent = this.splitContainer1.Panel2;
            LeaveCalender.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveCalender);
            LeaveCalender.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveCalender.Width)) / 2), 0);
            LeaveCalender.WindowState = FormWindowState.Normal;
            LeaveCalender.StartPosition = FormStartPosition.CenterParent;
            LeaveCalender.Show();
            LeaveCalender.BringToFront();
        }

        private void RbnBtnMobileDet_Click(object sender, EventArgs e)
        {
           
        }

        private void rbnbtnLWFFrm_Click(object sender, EventArgs e)
        {
           
        }

        private void spmobilededution_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            mobilededuct.TopLevel = false;
            mobilededuct.Parent = this.splitContainer1.Panel2;
            mobilededuct.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(mobilededuct);
            mobilededuct.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(mobilededuct.Width)) / 2), 0);
            mobilededuct.WindowState = FormWindowState.Normal;
            mobilededuct.StartPosition = FormStartPosition.CenterParent;
            mobilededuct.Show();
            mobilededuct.BringToFront();
        }

        private void splwfdedution_Click(object sender, EventArgs e)
        {
            FrmLWF Laber = new FrmLWF();
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            Laber.TopLevel = false;
            Laber.Parent = this.splitContainer1.Panel2;
            Laber.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Laber);
            Laber.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Laber.Width)) / 2), 0);
            Laber.WindowState = FormWindowState.Normal;
            Laber.StartPosition = FormStartPosition.CenterParent;
            Laber.Show();
            Laber.BringToFront();
        }

        private void SpResignationForm_Click(object sender, EventArgs e)
        {
            FrmResignationForm Resignation = new FrmResignationForm();
          splitContainer1.Panel2.Controls.Clear();
            Resignation.TopLevel = false;
            Resignation.Parent = this.splitContainer1.Panel2;
            Resignation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Resignation);
            Resignation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Resignation.Width)) / 2), 0);
            Resignation.WindowState = FormWindowState.Normal;
            Resignation.StartPosition = FormStartPosition.CenterParent;
            Resignation.Show();
            Resignation.BringToFront();
        }

        private void SpResignationApp_Click(object sender, EventArgs e)
        {
            FrmResignationApproval ResignationApproval = new FrmResignationApproval();
          splitContainer1.Panel2.Controls.Clear();
            ResignationApproval.TopLevel = false;
            ResignationApproval.Parent = this.splitContainer1.Panel2;
            ResignationApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ResignationApproval);
            ResignationApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ResignationApproval.Width)) / 2), 0);
            ResignationApproval.WindowState = FormWindowState.Normal;
            ResignationApproval.StartPosition = FormStartPosition.CenterParent;
            ResignationApproval.Show();
            ResignationApproval.BringToFront();
        }

        private void SpFinalSettlement_Click(object sender, EventArgs e)
        {
            FinalSettle.Hide();
          splitContainer1.Panel2.Controls.Clear();
            FinalSettle.TopLevel = false;
            FinalSettle.Parent = this.splitContainer1.Panel2;
            FinalSettle.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalSettle);
            FinalSettle.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalSettle.Width)) / 2), 0);
            FinalSettle.WindowState = FormWindowState.Normal;
            FinalSettle.StartPosition = FormStartPosition.CenterParent;
            FinalSettle.Show();
            FinalSettle.BringToFront();
        }

        private void SpLeaveRequest_Click(object sender, EventArgs e)
        {
            FrmLeaveRequestEmp LeaveRequestEmp = new FrmLeaveRequestEmp();
          splitContainer1.Panel2.Controls.Clear();
            LeaveRequestEmp.TopLevel = false;
            LeaveRequestEmp.Parent = this.splitContainer1.Panel2;
            LeaveRequestEmp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveRequestEmp);
            LeaveRequestEmp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveRequestEmp.Width)) / 2), 0);
            LeaveRequestEmp.WindowState = FormWindowState.Normal;
            LeaveRequestEmp.StartPosition = FormStartPosition.CenterParent;
            LeaveRequestEmp.Show();
            LeaveRequestEmp.BringToFront();
        }

        private void spLeaveform_Click(object sender, EventArgs e)
        {
            FrmPermissionRequestEmp PermissionRequestEmp = new FrmPermissionRequestEmp();
          splitContainer1.Panel2.Controls.Clear();
            PermissionRequestEmp.TopLevel = false;
            PermissionRequestEmp.Parent = this.splitContainer1.Panel2;
            PermissionRequestEmp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PermissionRequestEmp);
            PermissionRequestEmp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PermissionRequestEmp.Width)) / 2), 0);
            PermissionRequestEmp.WindowState = FormWindowState.Normal;
            PermissionRequestEmp.StartPosition = FormStartPosition.CenterParent;
            PermissionRequestEmp.Show();
            PermissionRequestEmp.BringToFront();
        }

        private void SpEmpJoinDetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("EmpJoinDet", "ViwEmpMonth", "Reports\\EmployeeJoinDet.rpt", "EmployeeCode", "Employee Code", "Reports\\EmployeeJoinDet.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Employee Join Details", 0);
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

        private void spEMpBirthDay_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("EmpBirthDet", "ViwBirthMonth", "Reports\\EmployeeBirthday.rpt", "EmployeeCode", "Employee Code", "Reports\\EmployeeBirthday.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Employee BirthDay Details", 0);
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

        private void spleavecalender_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("LeaveCal", "viwLeaveCalendarRPt", "Reports\\LeaveCalendar.rpt", "", " ", "Reports\\LeaveCalendar.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Leave Calendar", 0);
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

        private void spbonusdetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("BonusDet", "Tbl_BonusHd", "Reports\\BonusDetail.rpt", "TransactionNo", "Transaction No", "Reports\\BonusDetail.rpt", "TransactionDate", "Transaction Date", 0, "TransactionDate", 0, 0, 0, "", "", "", "", 0, "Bonus Detail", 1);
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

        private void spemployeedetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MobileDet", "Tbl_MobileDetails", "Reports\\MobileDetails.rpt", "DepartmentCode", "Department Code", "Reports\\MobileDetails.rpt", "MobileNo", "Mobile No", 0, "", 0, 0, 0, "MobileNo", "Mobile Number", "", " ", 0, "Mobile Detail Report", 0);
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

        private void RBtnVPP_Click(object sender, EventArgs e)
        {
            //FrmVppPayaple VPP = new FrmVppPayaple();
            //ControlsMin();
            ////splitContainer1.Panel2.Controls.Clear();
            //VPP.TopLevel = false;
            //VPP.Parent = this.splitContainer1.Panel2;
            //VPP.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(VPP);
            //VPP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(VPP.Width)) / 2), 0);
            //VPP.WindowState = FormWindowState.Normal;
            //VPP.StartPosition = FormStartPosition.CenterParent;
            //VPP.Show();
            //VPP.BringToFront();
        }

        private void RBtnOTAllocationRpt_Click(object sender, EventArgs e)
        {
            OTAllocationRpt OTRpt = new OTAllocationRpt();
          splitContainer1.Panel2.Controls.Clear();
            OTRpt.TopLevel = false;
            OTRpt.Parent = this.splitContainer1.Panel2;
            OTRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OTRpt);
            OTRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OTRpt.Width)) / 2), 0);
            OTRpt.WindowState = FormWindowState.Normal;
            OTRpt.StartPosition = FormStartPosition.CenterParent;
            OTRpt.Show();
            OTRpt.BringToFront();

        }

        private void spRequest_Click(object sender, EventArgs e)
        {

        }

        private void RbtnRuleEngine_Click(object sender, EventArgs e)
        {
            FrmRuleEngine OTRpt = new FrmRuleEngine();
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            OTRpt.TopLevel = false;
            OTRpt.Parent = this.splitContainer1.Panel2;
            OTRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OTRpt);
            OTRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OTRpt.Width)) / 2), 0);
            OTRpt.WindowState = FormWindowState.Normal;
            OTRpt.StartPosition = FormStartPosition.CenterParent;
            OTRpt.Show();
            OTRpt.BringToFront();
        }

       

        private void RbtnOTConfirmation_Click(object sender, EventArgs e)
        {
            FrmOTConfirmation OTCON = new FrmOTConfirmation();
          splitContainer1.Panel2.Controls.Clear();
            OTCON.TopLevel = false;
            OTCON.Parent = this.splitContainer1.Panel2;
            OTCON.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OTCON);
            OTCON.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OTCON.Width)) / 2), 0);
            OTCON.WindowState = FormWindowState.Normal;
            OTCON.StartPosition = FormStartPosition.CenterParent;
            OTCON.Show();
            OTCON.BringToFront();
        }

        private void RbtnOTCalculation_Click(object sender, EventArgs e)
        {
            FrmOTCalculation OTCAL = new FrmOTCalculation();
          splitContainer1.Panel2.Controls.Clear();
            OTCAL.TopLevel = false;
            OTCAL.Parent = this.splitContainer1.Panel2;
            OTCAL.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OTCAL);
            OTCAL.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OTCAL.Width)) / 2), 0);
            OTCAL.WindowState = FormWindowState.Normal;
            OTCAL.StartPosition = FormStartPosition.CenterParent;
            OTCAL.Show();
            OTCAL.BringToFront();
        }

        private void RbnBtnFandF_Click_1(object sender, EventArgs e)
        {
            FinalSettle.Hide();
          splitContainer1.Panel2.Controls.Clear();
            FinalSettle.TopLevel = false;
            FinalSettle.Parent = this.splitContainer1.Panel2;
            FinalSettle.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalSettle);
            FinalSettle.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalSettle.Width)) / 2), 0);
            FinalSettle.WindowState = FormWindowState.Normal;
            FinalSettle.StartPosition = FormStartPosition.CenterParent;
            FinalSettle.Show();
            FinalSettle.BringToFront();
        }

        private void RptnLWF_Click(object sender, EventArgs e)
        {
            //ContractWork.Hide();
            FrmLWF lwf = new FrmLWF();
          splitContainer1.Panel2.Controls.Clear();
            lwf.TopLevel = false;
            lwf.Parent = this.splitContainer1.Panel2;
            lwf.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(lwf);
            lwf.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(lwf.Width)) / 2), 0);
            lwf.WindowState = FormWindowState.Normal;
            lwf.StartPosition = FormStartPosition.CenterParent;
            lwf.Show();
            lwf.BringToFront(); 
        }

        private void RbnRotationalShift_Click(object sender, EventArgs e)
        {
            FrmRotationalShift RotationalShift = new FrmRotationalShift();
          splitContainer1.Panel2.Controls.Clear();
            RotationalShift.TopLevel = false;
            RotationalShift.Parent = this.splitContainer1.Panel2;
            RotationalShift.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RotationalShift);
            RotationalShift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RotationalShift.Width)) / 2), 0);
            RotationalShift.WindowState = FormWindowState.Normal;
            RotationalShift.StartPosition = FormStartPosition.CenterParent;
            RotationalShift.Show();
            RotationalShift.BringToFront();
        }

        private void RbnLeaveBalance_Click(object sender, EventArgs e)
        {
            FrmLeaveBalance LeaveBalance = new FrmLeaveBalance();
          splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbnManualAmount_Click(object sender, EventArgs e)
        {
            FrmSalaryManualAmount SalaryManualAmount = new FrmSalaryManualAmount();
          splitContainer1.Panel2.Controls.Clear();
            SalaryManualAmount.TopLevel = false;
            SalaryManualAmount.Parent = this.splitContainer1.Panel2;
            SalaryManualAmount.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalaryManualAmount);
            SalaryManualAmount.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalaryManualAmount.Width)) / 2), 0);
            SalaryManualAmount.WindowState = FormWindowState.Normal;
            SalaryManualAmount.StartPosition = FormStartPosition.CenterParent;
            SalaryManualAmount.Show();
            SalaryManualAmount.BringToFront();
        }

        private void RbtnAttendanceEntry1_Click(object sender, EventArgs e)
        {
           // ContractWork.Hide();
            FrmAttendanceEntryMain EntryMain = new FrmAttendanceEntryMain();
          splitContainer1.Panel2.Controls.Clear();
            EntryMain.TopLevel = false;
            EntryMain.Parent = this.splitContainer1.Panel2;
            EntryMain.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EntryMain);
            EntryMain.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EntryMain.Width)) / 2), 0);
            EntryMain.WindowState = FormWindowState.Normal;
            EntryMain.StartPosition = FormStartPosition.CenterParent;
            EntryMain.Show();
            EntryMain.BringToFront(); 
        }

        private void RbtnInOut_Click(object sender, EventArgs e)
        {
            //ContractWork.Hide();
            FrmInOutDetails InOutDetails = new FrmInOutDetails();
          splitContainer1.Panel2.Controls.Clear();
            InOutDetails.TopLevel = false;
            InOutDetails.Parent = this.splitContainer1.Panel2;
            InOutDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InOutDetails);
            InOutDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InOutDetails.Width)) / 2), 0);
            InOutDetails.WindowState = FormWindowState.Normal;
            InOutDetails.StartPosition = FormStartPosition.CenterParent;
            InOutDetails.Show();
            InOutDetails.BringToFront(); 
        }

        private void RbnOTFORM_Click(object sender, EventArgs e)
        {
            //ContractWork.Hide();
            FrmFormOT FormOT = new FrmFormOT();
          splitContainer1.Panel2.Controls.Clear();
            FormOT.TopLevel = false;
            FormOT.Parent = this.splitContainer1.Panel2;
            FormOT.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FormOT);
            FormOT.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FormOT.Width)) / 2), 0);
            FormOT.WindowState = FormWindowState.Normal;
            FormOT.StartPosition = FormStartPosition.CenterParent;
            FormOT.Show();
            FormOT.BringToFront(); 
        }

        private void RbnRotationalShiftReport_Click(object sender, EventArgs e)
        {
           // ContractWork.Hide();
            RotationalShiftReport RotationalShiftReport = new RotationalShiftReport();
          splitContainer1.Panel2.Controls.Clear();
            RotationalShiftReport.TopLevel = false;
            RotationalShiftReport.Parent = this.splitContainer1.Panel2;
            RotationalShiftReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RotationalShiftReport);
            RotationalShiftReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RotationalShiftReport.Width)) / 2), 0);
            RotationalShiftReport.WindowState = FormWindowState.Normal;
            RotationalShiftReport.StartPosition = FormStartPosition.CenterParent;
            RotationalShiftReport.Show();
            RotationalShiftReport.BringToFront(); 
        }

        private void RbnShiftChangeMaster_Click(object sender, EventArgs e)
        {
            //ContractWork.Hide();
            RotationalShiftChange ShiftChangeMaster = new RotationalShiftChange();
          splitContainer1.Panel2.Controls.Clear();
            ShiftChangeMaster.TopLevel = false;
            ShiftChangeMaster.Parent = this.splitContainer1.Panel2;
            ShiftChangeMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ShiftChangeMaster);
            ShiftChangeMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ShiftChangeMaster.Width)) / 2), 0);
            ShiftChangeMaster.WindowState = FormWindowState.Normal;
            ShiftChangeMaster.StartPosition = FormStartPosition.CenterParent;
            ShiftChangeMaster.Show();
            ShiftChangeMaster.BringToFront(); 
        }

        private void RbnEmployeereport_Click(object sender, EventArgs e)
        {
            EmployeeReport EmployeeReport = new EmployeeReport();
            ContractWork.Hide();
          splitContainer1.Panel2.Controls.Clear();
            EmployeeReport.TopLevel = false;
            EmployeeReport.Parent = this.splitContainer1.Panel2;
            EmployeeReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmployeeReport);
            EmployeeReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmployeeReport.Width)) / 2), 0);
            EmployeeReport.WindowState = FormWindowState.Normal;
            EmployeeReport.StartPosition = FormStartPosition.CenterParent;
            EmployeeReport.Show();
            EmployeeReport.BringToFront(); 
        }

        private void RbnESi_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 1;
            FrmEsiRpt EmployeeReport = new FrmEsiRpt();
            ContractWork.Hide();
          splitContainer1.Panel2.Controls.Clear();
            EmployeeReport.TopLevel = false;
            EmployeeReport.Parent = this.splitContainer1.Panel2;
            EmployeeReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmployeeReport);
            EmployeeReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmployeeReport.Width)) / 2), 0);
            EmployeeReport.WindowState = FormWindowState.Normal;
            EmployeeReport.StartPosition = FormStartPosition.CenterParent;
            EmployeeReport.Show();
            EmployeeReport.BringToFront(); 
        }

        private void RbnPF_Click(object sender, EventArgs e)
        {
            MdlAuto.EmployeeReport = 1;
            FrmPFRpt EmployeeReport = new FrmPFRpt();
            ContractWork.Hide();
          splitContainer1.Panel2.Controls.Clear();
            EmployeeReport.TopLevel = false;
            EmployeeReport.Parent = this.splitContainer1.Panel2;
            EmployeeReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmployeeReport);
            EmployeeReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmployeeReport.Width)) / 2), 0);
            EmployeeReport.WindowState = FormWindowState.Normal;
            EmployeeReport.StartPosition = FormStartPosition.CenterParent;
            EmployeeReport.Show();
            EmployeeReport.BringToFront(); 
        }

        private void RbnAttendance_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Attendance", "ViwEmployeeAttendanceDet", "Reports\\AttendanceDet.rpt", "EmployeeCode", "Employee Code", "Reports\\AttendanceDet.rpt", "", "", 0, "AttendanceDate", 0, 0, 0, "", "", "", "", 0, "Attendance Details", 1);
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

        private void RbnPayslip_Click(object sender, EventArgs e)
        {
            FrmPaySlip PaySlip = new FrmPaySlip();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            PaySlip.TopLevel = false;
            PaySlip.Parent = this.splitContainer1.Panel2;
            PaySlip.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PaySlip);
            PaySlip.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PaySlip.Width)) / 2), 0);
            PaySlip.WindowState = FormWindowState.Normal;
            PaySlip.StartPosition = FormStartPosition.CenterParent;
            PaySlip.Show();
            PaySlip.BringToFront();
        }

        private void RbnSalaryStatement_Click(object sender, EventArgs e)
        {
            SalaryProcessRpt SalaryProcess = new SalaryProcessRpt();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
            SalaryProcess.TopLevel = false;
            SalaryProcess.Parent = this.splitContainer1.Panel2;
            SalaryProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalaryProcess);
            SalaryProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalaryProcess.Width)) / 2), 0);
            SalaryProcess.WindowState = FormWindowState.Normal;
            SalaryProcess.StartPosition = FormStartPosition.CenterParent;
            SalaryProcess.Show();
            SalaryProcess.BringToFront();
        }

        private void RbnAttendanceChange_Click(object sender, EventArgs e)
        {
            FrmAttendanceChange AttendanceChange = new FrmAttendanceChange();
          splitContainer1.Panel2.Controls.Clear();
            AttendanceChange.TopLevel = false;
            AttendanceChange.Parent = this.splitContainer1.Panel2;
            AttendanceChange.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AttendanceChange);
            AttendanceChange.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AttendanceChange.Width)) / 2), 0);
            AttendanceChange.WindowState = FormWindowState.Normal;
            AttendanceChange.StartPosition = FormStartPosition.CenterParent;
            AttendanceChange.Show();
            AttendanceChange.BringToFront();
        }

        private void RbnLoanOutstanding_Click(object sender, EventArgs e)
        {
            FrmLoanOutStandRpt LoanOutStandRpt = new FrmLoanOutStandRpt();
          splitContainer1.Panel2.Controls.Clear();
            LoanOutStandRpt.TopLevel = false;
            LoanOutStandRpt.Parent = this.splitContainer1.Panel2;
            LoanOutStandRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LoanOutStandRpt);
            LoanOutStandRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LoanOutStandRpt.Width)) / 2), 0);
            LoanOutStandRpt.WindowState = FormWindowState.Normal;
            LoanOutStandRpt.StartPosition = FormStartPosition.CenterParent;
            LoanOutStandRpt.Show();
            LoanOutStandRpt.BringToFront();
        }

        private void RbnPunchChangeReports_Click(object sender, EventArgs e)
        {
            FrmPunchChangeDetails PunchChangeDetails = new FrmPunchChangeDetails();
          splitContainer1.Panel2.Controls.Clear();
            PunchChangeDetails.TopLevel = false;
            PunchChangeDetails.Parent = this.splitContainer1.Panel2;
            PunchChangeDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PunchChangeDetails);
            PunchChangeDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PunchChangeDetails.Width)) / 2), 0);
            PunchChangeDetails.WindowState = FormWindowState.Normal;
            PunchChangeDetails.StartPosition = FormStartPosition.CenterParent;
            PunchChangeDetails.Show();
            PunchChangeDetails.BringToFront();
        }

        private void RbnArrearprocessrpt_Click(object sender, EventArgs e)
        {
            ArrearProcessRpt arrearprocessRpt = new ArrearProcessRpt();
          splitContainer1.Panel2.Controls.Clear();
            arrearprocessRpt.TopLevel = false;
            arrearprocessRpt.Parent = this.splitContainer1.Panel2;
            arrearprocessRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(arrearprocessRpt);
            arrearprocessRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(arrearprocessRpt.Width)) / 2), 0);
            arrearprocessRpt.WindowState = FormWindowState.Normal;
            arrearprocessRpt.StartPosition = FormStartPosition.CenterParent;
            arrearprocessRpt.Show();
            arrearprocessRpt.BringToFront();
        }

        private void RbtnPayType_Click(object sender, EventArgs e)
        {
            frmPayMode arrearprocessRpt = new frmPayMode();
          splitContainer1.Panel2.Controls.Clear();
            arrearprocessRpt.TopLevel = false;
            arrearprocessRpt.Parent = this.splitContainer1.Panel2;
            arrearprocessRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(arrearprocessRpt);
            arrearprocessRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(arrearprocessRpt.Width)) / 2), 0);
            arrearprocessRpt.WindowState = FormWindowState.Normal;
            arrearprocessRpt.StartPosition = FormStartPosition.CenterParent;
            arrearprocessRpt.Show();
            arrearprocessRpt.BringToFront();
        }

        private void RbtnOtCalNew_Click(object sender, EventArgs e)
        {

            FrmOTCalculationNew OtCalNew = new FrmOTCalculationNew();
          splitContainer1.Panel2.Controls.Clear();
            OtCalNew.TopLevel = false;
            OtCalNew.Parent = this.splitContainer1.Panel2;
            OtCalNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OtCalNew);
            OtCalNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OtCalNew.Width)) / 2), 0);
            OtCalNew.WindowState = FormWindowState.Normal;
            OtCalNew.StartPosition = FormStartPosition.CenterParent;
            OtCalNew.Show();
            OtCalNew.BringToFront();

        }

        private void RbtnLeaveEnCashment_Click(object sender, EventArgs e)
        {
            FrmLeaveEnhancement LeaveEnhancement = new FrmLeaveEnhancement();
          splitContainer1.Panel2.Controls.Clear();
            LeaveEnhancement.TopLevel = false;
            LeaveEnhancement.Parent = this.splitContainer1.Panel2;
            LeaveEnhancement.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveEnhancement);
            LeaveEnhancement.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveEnhancement.Width)) / 2), 0);
            LeaveEnhancement.WindowState = FormWindowState.Normal;
            LeaveEnhancement.StartPosition = FormStartPosition.CenterParent;
            LeaveEnhancement.Show();
            LeaveEnhancement.BringToFront();
        }

        private void RbtnAllowanceDetails_Click(object sender, EventArgs e)
        {
            FrmAllowanceDetails Allowance = new FrmAllowanceDetails();
          splitContainer1.Panel2.Controls.Clear();
            Allowance.TopLevel = false;
            Allowance.Parent = this.splitContainer1.Panel2;
            Allowance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Allowance);
            Allowance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Allowance.Width)) / 2), 0);
            Allowance.WindowState = FormWindowState.Normal;
            Allowance.StartPosition = FormStartPosition.CenterParent;
            Allowance.Show();
            Allowance.BringToFront();
        }

        private void RbtnInOutDetails_Click(object sender, EventArgs e)
        {
            FrmAttendanceINOut_Details InOutDetails = new FrmAttendanceINOut_Details();
          splitContainer1.Panel2.Controls.Clear();
            InOutDetails.TopLevel = false;
            InOutDetails.Parent = this.splitContainer1.Panel2;
            InOutDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InOutDetails);
            InOutDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InOutDetails.Width)) / 2), 0);
            InOutDetails.WindowState = FormWindowState.Normal;
            InOutDetails.StartPosition = FormStartPosition.CenterParent;
            InOutDetails.Show();
            InOutDetails.BringToFront();
        }

        private void RbtnOTReports_Click(object sender, EventArgs e)
        {
            FrmOTReport OT = new FrmOTReport();
          splitContainer1.Panel2.Controls.Clear();
            OT.TopLevel = false;
            OT.Parent = this.splitContainer1.Panel2;
            OT.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OT);
            OT.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OT.Width)) / 2), 0);
            OT.WindowState = FormWindowState.Normal;
            OT.StartPosition = FormStartPosition.CenterParent;
            OT.Show();
            OT.BringToFront();
        }

        private void RbtnLeaveUsedDetails_Click(object sender, EventArgs e)
        {
            FrmLeaveUsedData LUD = new FrmLeaveUsedData();
          splitContainer1.Panel2.Controls.Clear();
            LUD.TopLevel = false;
            LUD.Parent = this.splitContainer1.Panel2;
            LUD.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LUD);
            LUD.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LUD.Width)) / 2), 0);
            LUD.WindowState = FormWindowState.Normal;
            LUD.StartPosition = FormStartPosition.CenterParent;
            LUD.Show();
            LUD.BringToFront();
        }

        private void RbtnEmpJoinREsignDetails_Click(object sender, EventArgs e)
        {
            FrmEmployeeDetailsRpt EDR = new FrmEmployeeDetailsRpt();
          splitContainer1.Panel2.Controls.Clear();
            EDR.TopLevel = false;
            EDR.Parent = this.splitContainer1.Panel2;
            EDR.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EDR);
            EDR.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EDR.Width)) / 2), 0);
            EDR.WindowState = FormWindowState.Normal;
            EDR.StartPosition = FormStartPosition.CenterParent;
            EDR.Show();
            EDR.BringToFront();

        }

        private void RbtnLeaveAbsentDetails_Click(object sender, EventArgs e)
        {
            FrmLeaveAndAbsentDetails LAA = new FrmLeaveAndAbsentDetails();
          splitContainer1.Panel2.Controls.Clear();
            LAA.TopLevel = false;
            LAA.Parent = this.splitContainer1.Panel2;
            LAA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LAA);
            LAA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LAA.Width)) / 2), 0);
            LAA.WindowState = FormWindowState.Normal;
            LAA.StartPosition = FormStartPosition.CenterParent;
            LAA.Show();
            LAA.BringToFront();
        }

        private void RbtnPresentDetails_Click(object sender, EventArgs e)
        {
            FrmDailyShiftPresentDetails DSPD = new FrmDailyShiftPresentDetails();
          splitContainer1.Panel2.Controls.Clear();
            DSPD.TopLevel = false;
            DSPD.Parent = this.splitContainer1.Panel2;
            DSPD.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DSPD);
            DSPD.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DSPD.Width)) / 2), 0);
            DSPD.WindowState = FormWindowState.Normal;
            DSPD.StartPosition = FormStartPosition.CenterParent;
            DSPD.Show();
            DSPD.BringToFront();
        }

        private void RbtnManPowerStatus_Click(object sender, EventArgs e)
        {
            FrmManPowerStatus MPStatus = new FrmManPowerStatus();
          splitContainer1.Panel2.Controls.Clear();
            MPStatus.TopLevel = false;
            MPStatus.Parent = this.splitContainer1.Panel2;
            MPStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MPStatus);
            MPStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MPStatus.Width)) / 2), 0);
            MPStatus.WindowState = FormWindowState.Normal;
            MPStatus.StartPosition = FormStartPosition.CenterParent;
            MPStatus.Show();
            MPStatus.BringToFront();
        }

        private void RbtnLeaveBalance_Click(object sender, EventArgs e)
        {
            FrmLeaveBalanceRpt LeaveBalance = new FrmLeaveBalanceRpt();
          splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnProgramMaster_Click(object sender, EventArgs e)
        {
            FrmProgramMaster LeaveBalance = new FrmProgramMaster();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
            //calLoad();

        }

        private void RbtnTrainingCalender_Click(object sender, EventArgs e)
        {
            FrmTrainingCalender LeaveBalance = new FrmTrainingCalender();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingParticipants_Click(object sender, EventArgs e)
        {
           
           

        }

        private void RbtnTrainingAttendance_Click(object sender, EventArgs e)
        {
          
           
        }

        private void RbtntrainingUnderstanding_Click(object sender, EventArgs e)
        {
            
           

        }

        private void RbtnTrainingFeedback_Click(object sender, EventArgs e)
        {
            
     

        }

        private void RbtnQuestionPreparation_Click(object sender, EventArgs e)
        {
           
          

        }

        private void RbtnExam_Click(object sender, EventArgs e)
        {
         
        

        }

        private void RbtnSchedulerCalendar_Click(object sender, EventArgs e)
        {
            //FrmScheduleCalendar LeaveBalance = new FrmScheduleCalendar();
            ////splitContainer1.Panel2.Controls.Clear();
            //LeaveBalance.TopLevel = false;
            //LeaveBalance.Parent = this.splitContainer1.Panel2;
            //LeaveBalance.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(LeaveBalance);
            //LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            //LeaveBalance.WindowState = FormWindowState.Normal;
            //LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            //LeaveBalance.Show();
            //LeaveBalance.BringToFront();
        }

        private void RbtnTrainingAttendanceRpt_Click(object sender, EventArgs e)
        {
           
          

        }

        private void RbtnTrainingFeedbackRpt_Click(object sender, EventArgs e)
        {
           
           
        }

        private void RbtnDimensionMaster_Click(object sender, EventArgs e)
        {
            FrmDimensionMaster LeaveBalance = new FrmDimensionMaster();
          splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
         
        }

        private void RbtnProgramPlanvsActual_Click(object sender, EventArgs e)
        {
            FrmProgramPlanVsActual StockValue = new FrmProgramPlanVsActual();
            StockValue.WindowState = FormWindowState.Maximized;
            calLoad();
            StockValue.Show();
            StockValue.BringToFront();
          

        }

        private void RbtnTrainingCalendarPlanvsActual_Click(object sender, EventArgs e)
        {
            FrmTrainingCalendarReport StockValue = new FrmTrainingCalendarReport();
            StockValue.WindowState = FormWindowState.Maximized;
            calLoad();
            StockValue.Show();
            StockValue.BringToFront();
        

        }

        private void RbtnSkillMaster_Click(object sender, EventArgs e)
        {
            
            
        }

        private void RbtnSkillUpdate_Click(object sender, EventArgs e)
        {
           
            
        }

        private void RbtnSkillMatrixReport_Click(object sender, EventArgs e)
        {
           
            
        }

        private void RbtnSkillMaster_Click_1(object sender, EventArgs e)
        {
            FrmSkillMaster LeaveBalance = new FrmSkillMaster();
          splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
           
        }

        private void RbtnSkillUpdate_Click_1(object sender, EventArgs e)
        {
            FrmSkillUpdate LeaveBalance = new FrmSkillUpdate();
          splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
            
        }

        private void RbtnSkillMatrixReport_Click_1(object sender, EventArgs e)
        {
            FrmSkillMatrixReport StockValue = new FrmSkillMatrixReport();
            StockValue.WindowState = FormWindowState.Maximized;
            StockValue.Show();
            StockValue.BringToFront();
            calLoad();

        }

        private void RbtnProgramMasterRpt_Click(object sender, EventArgs e)
        {
           
         
        }

        private void RbtnTrainingEvaluation_Click(object sender, EventArgs e)
        {
            
           
        }

        private void RbtnTrainingEvaluationRpt_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
          splitContainer1.Panel2.Controls.Clear();
        //  ReportAssign("TrainingAttendance", "Tbl_TrainingAttendanceHD", "Reports\\TrainingAttendance.rpt", "EntryNo", "Entry No", "Reports\\TrainingAttendance.rpt", "", "", 0, "EntDate", 0, 1, 0, "Topic", "Program Name", "", "", 0, "Training Attendance", 1);
          ReportAssign("TrainingEvaluation", "Tbl_TrainingEvaluationHD", "Reports\\TrainingEvaluation1.rpt", "EntryNo", "Entry No", "Reports\\TrainingEvaluation1.rpt", "", "", 0, "EntDate", 0, 1, 0, "Program", "Program Name", "", "", 0, "Training Evaluation", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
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

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectScheduleCalendar("LMonthYear", label1.Text, label2.Text, "");
            if (dt.Rows.Count > 0)
            {
                label1.Text = Convert.ToString(dt.Rows[0]["MonthNames"]);
            }
            label2.Text = label2.Text;
            if (dt.Rows.Count == 0)
            {
                label1.Text = "January";
                label2.Text = Convert.ToString(Convert.ToDouble(label2.Text) + 1);
            }
            MdlAuto.year = label2.Text;
            MdlAuto.Month = label1.Text;
            Process(label1.Text, label2.Text);
        }
        private void Process(String Month = "", String Year = "")
        {
            string month = Month;// should be in the format of Jan, Feb, Mar, Apr, etc...
            int yearofMonth = Convert.ToInt32(Year);
            DateTime dateTime = Convert.ToDateTime("01-" + month + "-" + yearofMonth);
            DataRow dr;
            DataTable dt = new DataTable();
            dt.Columns.Add("Mon");
            dt.Columns.Add("Tue");
            dt.Columns.Add("Wed");
            dt.Columns.Add("Thu");
            dt.Columns.Add("Fri");
            dt.Columns.Add("Sat");
            dt.Columns.Add("Sun");
            dr = dt.NewRow();
            for (int i = 0; i < DateTime.DaysInMonth(dateTime.Year, dateTime.Month); i += 1)
            {
                //txtMonth.Text = Convert.ToDateTime(dateTime.AddDays(0)).ToString("dddd");
                if (Convert.ToDateTime(dateTime.AddDays(i)).ToString("dddd") == "Monday")
                {
                    dr["Mon"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Tuesday")
                {
                    dr["Tue"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Wednesday")
                {
                    dr["Wed"] = i + 1;

                }
                if (dateTime.AddDays(i).ToString("dddd") == "Thursday")
                {
                    dr["Thu"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Friday")
                {
                    dr["Fri"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Saturday")
                {
                    dr["Sat"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Sunday")
                {
                    dr["Sun"] = i + 1;
                    dt.Rows.Add(dr);
                    dr = dt.NewRow();
                    continue;
                }
                if (i == DateTime.DaysInMonth(dateTime.Year, dateTime.Month) - 1)
                {
                    dt.Rows.Add(dr);
                    dr = dt.NewRow();

                }

            }

            GridView1.DataSource = dt;
            GridView1.Cols[0].Visible = false;
            for (int i = 0; i < GridView1.Rows.Count; i++)
            {
                GridView1.Rows[i].Height = 25;
            }
            for (int i = 0; i < GridView1.Cols.Count; i++)
            {
                GridView1.Cols[i].Width = 35;
            }


            DataTable dtplan = new DataTable();
            dtplan = BL.SelectScheduleCalendar("PlanProgram", label1.Text, label2.Text, "");
            C1.Win.C1FlexGrid.CellStyle cs = this.GridView1.Styles.Add("myStyle");
            cs.BackColor = Color.Green;
            if (dtplan.Rows.Count > 0)
            {
                for (int m = 1; m < GridView1.Cols.Count; m++)
                {
                    for (int k = 1; k < GridView1.Rows.Count; k++)
                    {
                        var Results = from Row in dtplan.AsEnumerable()
                                      where Row.Field<string>("Dayno") == Convert.ToString(GridView1[k, m])

                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            this.GridView1.SetCellStyle(k, m, cs);
                        }
                    }
                }
            }



        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectScheduleCalendar("PMonthYear", label1.Text, label2.Text, "");
            if (dt.Rows.Count > 0)
            {
                label1.Text = Convert.ToString(dt.Rows[0]["MonthNames"]);
            }
            label2.Text = label2.Text;
            if (dt.Rows.Count == 0)
            {
                label1.Text = "December";
                label2.Text = Convert.ToString(Convert.ToDouble(label2.Text) - 1);
            }
            MdlAuto.year = label2.Text;
            MdlAuto.Month = label1.Text;
            Process(label1.Text, label2.Text);
            //label1.Text = DateTime.Now.AddMonths(-1).ToString("MMMM") + ' ' + String.Format("{0:yyyy}", DateTime.Now);
        }

        private void GridView1_MouseClick(object sender, MouseEventArgs e)
        {
            int selectedrow = GridView1.Row;
            int selectedcol = GridView1.Col;
            DataTable dtplan = new DataTable();
            dtplan = BL.SelectScheduleCalendar("PlanProgramDetails", label1.Text, label2.Text, Convert.ToString(GridView1[selectedrow, selectedcol]));
            FrmActualPrograms AP = new FrmActualPrograms(dtplan);
            if (dtplan.Rows.Count > 0)
            {
                AP.WindowState = FormWindowState.Normal;
                AP.StartPosition = FormStartPosition.CenterParent;
                AP.Show();
                AP.BringToFront();
                AP.Location = new Point(((Convert.ToInt32(splitContainer1.Panel2.ClientSize.Width) - Convert.ToInt32(AP.Width)) / 2), 0);
            }
        }

        private void RbtnProgramPlanvsActualNew_Click(object sender, EventArgs e)
        {
           
            

        }

        private void RbtnTrainingCalendernew_Click(object sender, EventArgs e)
        {
          
          
        }

        private void RbtnQuestionEvaluation_Click(object sender, EventArgs e)
        {
            //FrmQuestionEvaluation LeaveBalance = new FrmQuestionEvaluation();
            //splitContainer1.Panel2.Controls.Clear();
            //LeaveBalance.TopLevel = false;
            //LeaveBalance.Parent = this.splitContainer1.Panel2;
            //LeaveBalance.Dock = DockStyle.None;
            //calLoad();
            //splitContainer1.Panel2.Controls.Add(LeaveBalance);
            //LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            //LeaveBalance.WindowState = FormWindowState.Normal;
            //LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            //LeaveBalance.Show();
            //LeaveBalance.BringToFront();
           
        
        }

        private void RbtnQuestionEvaluationRpt_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnLevelMaster_Click(object sender, EventArgs e)
        {
            FrmEligibilityOE LeaveBalance = new FrmEligibilityOE();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnCellLeaderEvaluation_Click(object sender, EventArgs e)
        {
           

        }

        private void RbtnCellLeaderRpt_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnOperatorSkillAssessment_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnTrainingIndiv_Click(object sender, EventArgs e)
        {

            
        }

        private void RbtnTrainingCer_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnTrainingGroupReport_Click(object sender, EventArgs e)
        {
        }

        private void RbtnEmployeeLevelDetails_Click(object sender, EventArgs e)
        {
          
        }

        private void RbtnLevelExamEnrollment_Click(object sender, EventArgs e)
        {
            FrmLevelExamEnrollment LeaveBalance = new FrmLevelExamEnrollment();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnOperatorSkillAssessmentReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnExamDetailReport_Click(object sender, EventArgs e)
        {
            
        }

        private void ribbonGroup1_DialogLauncherClick(object sender, EventArgs e)
        {

        }

        private void RbtnTrainingUnderstand_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnTrainingFeedback1_Click(object sender, EventArgs e)
        {
          
        }

        private void RbtnExam1_Click(object sender, EventArgs e)
        {
            FrmExamlogin LeaveBalance = new FrmExamlogin();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingEvaluation1_Click(object sender, EventArgs e)
        {
       
        }

        private void RbtnQuestionEvaluation1_Click(object sender, EventArgs e)
        {
        
        }

        private void RbtnCellLeaderEvaluation1_Click(object sender, EventArgs e)
        {
          
        }

        private void RbtnOperatorSkillAssessment1_Click(object sender, EventArgs e)
        {
         
        }

        private void RbtnEmployeeLevelDetails1_Click(object sender, EventArgs e)
        {
         
        }

        private void RbtnLevelExamEnrollment1_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnSkillUpdate1_Click(object sender, EventArgs e)
        {
            FrmSkillUpdate LeaveBalance = new FrmSkillUpdate();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnSkillMaster1_Click(object sender, EventArgs e)
        {
            FrmSkillMaster LeaveBalance = new FrmSkillMaster();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnSkillMatrixReport1_Click(object sender, EventArgs e)
        {
            FrmSkillMatrixReport StockValue = new FrmSkillMatrixReport();
            StockValue.WindowState = FormWindowState.Maximized;
            calLoad();
            StockValue.Show();
            StockValue.BringToFront();
        }

        private void RbtnTrainingAttendanceRpt1_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("TrainingAttendance", "Tbl_TrainingAttendanceHD", "Reports\\TrainingAttendance.rpt", "EntryNo", "Entry No", "Reports\\TrainingAttendance.rpt", "", "", 0, "EntDate", 0, 1, 0, "Topic", "Program Name", "", "", 0, "Training Attendance", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnTrainingFeedbackRpt1_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("TrainingAttendance", "Tbl_TrainingAttendanceHD", "Reports\\TrainingAttendance.rpt", "EntryNo", "Entry No", "Reports\\TrainingAttendance.rpt", "", "", 0, "EntDate", 0, 1, 0, "Topic", "Program Name", "", "", 0, "Training Attendance", 1);
            ReportAssign("TrainingFeedback", "Tbl_TrainingFeedbackHD", "Reports\\TrainingFeedback.rpt", "EntryNo", "Entry No", "Reports\\TrainingFeedback.rpt", "", "", 0, "EntDate", 0, 1, 0, "CourseTitle", "Program Name", "", "", 0, "Training Feedback", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnProgramMasterRpt1_Click(object sender, EventArgs e)
        {
            FrmProgramMasterReport StockValue = new FrmProgramMasterReport();
            StockValue.WindowState = FormWindowState.Maximized;
            calLoad();
            StockValue.Show();
            StockValue.BringToFront();
        }

        private void RbtnQuestionEvaluationRpt1_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("QuestionEvaluation", "Tbl_QuestionEvaluationHD", "Reports\\QuestionEvaluation.rpt", "EvaluationNo", "Evaluation No", "Reports\\QuestionEvaluation.rpt", "", "", 0, "EvaluationDate", 0, 0, 0, "", "", "", "", 0, "Question Evaluation", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnProgramPlanvsActualNew1_Click(object sender, EventArgs e)
        {
            FrmProgramPlanVsActual StockValue = new FrmProgramPlanVsActual();
            StockValue.WindowState = FormWindowState.Maximized;
            calLoad();
            StockValue.Show();
            StockValue.BringToFront();
        }

        private void RbtnTrainingCalendernew1_Click(object sender, EventArgs e)
        {
            FrmTrainingCalendarReport StockValue = new FrmTrainingCalendarReport();
            StockValue.WindowState = FormWindowState.Maximized;
            calLoad();
            StockValue.Show();
            StockValue.BringToFront();
        }

        private void RbtnCellLeaderRpt1_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CellLeader", "Tbl_LeaderEvaluationHd", "Reports\\CellLeader.rpt", "EntryNo", "Evaluation No", "Reports\\CellLeader.rpt", "", "", 0, "EntDate", 0, 0, 0, "", "", "", "", 0, "Cell Leader Evaluation", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnTrainingIndiv1_Click(object sender, EventArgs e)
        {
            FrmTrainingindividual LeaveBalance = new FrmTrainingindividual();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingCer1_Click(object sender, EventArgs e)
        {
            FrmTrainingCertificate LeaveBalance = new FrmTrainingCertificate();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingGroupReport1_Click(object sender, EventArgs e)
        {

            FrmTrainingGroupReport LeaveBalance = new FrmTrainingGroupReport();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnOperatorSkillAssessmentReport1_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SkillAssessment", "Tbl_skillAssessmentHd", "Reports\\CrystalReport2.rpt", "EntryNo", "Evaluation No", "Reports\\CrystalReport2.rpt", "", "", 0, "EntDate", 0, 0, 0, "", "", "", "", 0, "Operator Skill Assessment", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnExamDetailReport1_Click(object sender, EventArgs e)
        {
            FrmExamDetailReport LeaveBalance = new FrmExamDetailReport();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingEvaluationRpt1_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //  ReportAssign("TrainingAttendance", "Tbl_TrainingAttendanceHD", "Reports\\TrainingAttendance.rpt", "EntryNo", "Entry No", "Reports\\TrainingAttendance.rpt", "", "", 0, "EntDate", 0, 1, 0, "Topic", "Program Name", "", "", 0, "Training Attendance", 1);
            ReportAssign("TrainingEvaluation", "Tbl_TrainingEvaluationHD", "Reports\\TrainingEvaluation1.rpt", "EntryNo", "Entry No", "Reports\\TrainingEvaluation1.rpt", "", "", 0, "EntDate", 0, 1, 0, "Program", "Program Name", "", "", 0, "Training Evaluation", 1);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();

        }

        private void RbtnTrainingFeedback_Click_1(object sender, EventArgs e)
        {
            FrmTrainingFeedback LeaveBalance = new FrmTrainingFeedback();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingEffective_Click(object sender, EventArgs e)
        {
            FrmTrainingEvaluation LeaveBalance = new FrmTrainingEvaluation();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingParticpant_Click(object sender, EventArgs e)
        {
            FrmTrainingParticipants LeaveBalance = new FrmTrainingParticipants();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainAttendance_Click(object sender, EventArgs e)
        {
            MdlAuto.Attendance = 0;
            FrmTrainingAttendance LeaveBalance = new FrmTrainingAttendance();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainUnderstand_Click(object sender, EventArgs e)
        {
            FrmTrainingUnderstanding LeaveBalance = new FrmTrainingUnderstanding();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnQuestEval_Click(object sender, EventArgs e)
        {
            FrmQuestionEvaluation ProductionItem = new FrmQuestionEvaluation();
            ProductionItem.WindowState = FormWindowState.Maximized;
            calLoad();
            ProductionItem.Show();
            ProductionItem.BringToFront();
        }

        private void RbtnQuestionPrepartion_Click(object sender, EventArgs e)
        {
            FrmQuestionPreparation LeaveBalance = new FrmQuestionPreparation();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnLevelExam_Click(object sender, EventArgs e)
        {
            FrmLevelExamEnrollment LeaveBalance = new FrmLevelExamEnrollment();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnOperatorSkillAssesment_Click(object sender, EventArgs e)
        {
            FrmOperatorSkillAssesment LeaveBalance = new FrmOperatorSkillAssesment();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnCellleaderEvaluation_Click_1(object sender, EventArgs e)
        {
            FrmCellLeaderEvaluation LeaveBalance = new FrmCellLeaderEvaluation();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnlevelDetails_Click(object sender, EventArgs e)
        {
            FrmEmployeeLevelDetails LeaveBalance = new FrmEmployeeLevelDetails();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingExam_Click(object sender, EventArgs e)
        {
            FrmTrainingExamEnrollment LeaveBalance = new FrmTrainingExamEnrollment();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        }

        private void RbtnTrainingExamDetails_Click(object sender, EventArgs e)
        {
            FrmEmployeeMarksDetails ProductionItem = new FrmEmployeeMarksDetails();
            ProductionItem.WindowState = FormWindowState.Maximized;
            calLoad();
            ProductionItem.Show();
            ProductionItem.BringToFront();
        }

        private void RbtnAttendanceChange_Click(object sender, EventArgs e)
        {
            MdlAuto.Attendance = 1;
            FrmTrainingAttendanceChange LeaveBalance = new FrmTrainingAttendanceChange();
            splitContainer1.Panel2.Controls.Clear();
            LeaveBalance.TopLevel = false;
            LeaveBalance.Parent = this.splitContainer1.Panel2;
            LeaveBalance.Dock = DockStyle.None;
            calLoad();
            splitContainer1.Panel2.Controls.Add(LeaveBalance);
            LeaveBalance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveBalance.Width)) / 2), 0);
            LeaveBalance.WindowState = FormWindowState.Normal;
            LeaveBalance.StartPosition = FormStartPosition.CenterParent;
            LeaveBalance.Show();
            LeaveBalance.BringToFront();
        } 

    }
}
