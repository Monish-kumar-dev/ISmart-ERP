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
    public partial class FrmPayrollMDInew : Form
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
        public FrmPayrollMDInew()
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

        private void FrmPayrollMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "HR -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnPayroll.Height - 5);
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
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnEmployeeGroup")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnEmployeeGroup);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLeave")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnLeave);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnShift")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnShift);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLoan")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnLoan);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "spRequest")
                        {
                            SW.SplitbuttonVisibleFalse(spRequest);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnOverTime")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnOverTime);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "spdedution")
                        {
                            SW.SplitbuttonVisibleFalse(spdedution);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "spresignation")
                        {
                            SW.SplitbuttonVisibleFalse(spresignation);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbnFormsSplit")
                        {
                            SW.SplitbuttonVisibleFalse(RbnFormsSplit);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        {
                            SW.SplitbuttonVisibleFalse(ribbonSplitButton1);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbnLeave")
                        {
                            SW.SplitbuttonVisibleFalse(RbnLeave);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RSBNAttendanceEntry")
                        {
                            SW.SplitbuttonVisibleFalse(RSBNAttendanceEntry);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton2")
                        {
                            SW.SplitbuttonVisibleFalse(ribbonSplitButton2);
                        }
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
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "HR", "");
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
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnEmployeeGroup")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnEmployeeGroup,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLeave")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnLeave,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnShift")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnShift,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLoan")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnLoan,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "spRequest")
                        {
                            SW.SplitbuttonVisibleTrue(spRequest,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnOverTime")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnOverTime,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "spdedution")
                        {
                            SW.SplitbuttonVisibleTrue(spdedution,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "spresignation")
                        {
                            SW.SplitbuttonVisibleTrue(spresignation,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbnFormsSplit")
                        {
                            SW.SplitbuttonVisibleTrue(RbnFormsSplit,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton1,Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbnLeave")
                        {
                            SW.SplitbuttonVisibleTrue(RbnLeave, Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RSBNAttendanceEntry")
                        {
                            SW.SplitbuttonVisibleTrue(RSBNAttendanceEntry, Dt);
                        }
                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton2")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton2, Dt);
                        }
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

        private void FrmPayrollMDInew_FormClosing(object sender, FormClosingEventArgs e)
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
            //splitContainer1.Panel2.Controls.Clear();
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
            //splitContainer1.Panel2.Controls.Clear();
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
            //splitContainer1.Panel2.Controls.Clear();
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
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Form15", "Tbl_EmployeeMaster", "Reports\\PFForm15.rpt", "EmployeeCode", "Employee Code", "Reports\\PFForm15.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Form 15", 0);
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
            //splitContainer1.Panel2.Controls.Clear();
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

        private void RbtnTDSNEWReport_Click(object sender, EventArgs e)
        {
            frmTDSRpt TDSRpt = new frmTDSRpt();
            splitContainer1.Panel2.Controls.Clear();
            TDSRpt.TopLevel = false;
            TDSRpt.Parent = this.splitContainer1.Panel2;
            TDSRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TDSRpt);
            TDSRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TDSRpt.Width)) / 2), 0);
            TDSRpt.WindowState = FormWindowState.Normal;
            TDSRpt.StartPosition = FormStartPosition.CenterParent;
            TDSRpt.Show();
            TDSRpt.BringToFront();
        }

        private void Rbtnpayele_Click(object sender, EventArgs e)
        {
           
            FrmPayElementMappingRpt PayElementMappingRpt = new FrmPayElementMappingRpt();
            splitContainer1.Panel2.Controls.Clear();
            PayElementMappingRpt.TopLevel = false;
            PayElementMappingRpt.Parent = this.splitContainer1.Panel2;
            PayElementMappingRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PayElementMappingRpt);
            PayElementMappingRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PayElementMappingRpt.Width)) / 2), 0);
            PayElementMappingRpt.WindowState = FormWindowState.Normal;
            PayElementMappingRpt.StartPosition = FormStartPosition.CenterParent;
            PayElementMappingRpt.Show();
            PayElementMappingRpt.BringToFront();
        }

        private void RbtnSalaryProcessSummRpt_Click(object sender, EventArgs e)
        {
            SalaryProcessCumRpt SalaryProcessCumRpt = new SalaryProcessCumRpt();
            ContractWork.Hide();
            splitContainer1.Panel2.Controls.Clear();
            SalaryProcessCumRpt.TopLevel = false;
            SalaryProcessCumRpt.Parent = this.splitContainer1.Panel2;
            SalaryProcessCumRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalaryProcessCumRpt);
            SalaryProcessCumRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalaryProcessCumRpt.Width)) / 2), 0);
            SalaryProcessCumRpt.WindowState = FormWindowState.Normal;
            SalaryProcessCumRpt.StartPosition = FormStartPosition.CenterParent;
            SalaryProcessCumRpt.Show();
            SalaryProcessCumRpt.BringToFront(); 
        }

        private void RBTNsalaryProcessrpt_Click(object sender, EventArgs e)
        {
            FrmSalaryComparisionReport CostRpt = new FrmSalaryComparisionReport();
            splitContainer1.Panel2.Controls.Clear();
            CostRpt.TopLevel = false;
            CostRpt.Parent = this.splitContainer1.Panel2;
            CostRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostRpt);
            CostRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostRpt.Width)) / 2), 0);
            CostRpt.WindowState = FormWindowState.Normal;
            CostRpt.StartPosition = FormStartPosition.CenterParent;
            CostRpt.Show();
            CostRpt.BringToFront();
        }

        private void RbtnSkillMaster_Click(object sender, EventArgs e)
        {
            FrmSkillMaster LeaveBalance = new FrmSkillMaster();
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

        private void RbtnSkillUpdate_Click(object sender, EventArgs e)
        {
            FrmSkillUpdate LeaveBalance = new FrmSkillUpdate();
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

        private void RbtnSkillMatrixReport_Click(object sender, EventArgs e)
        {
            FrmSkillMatrixReport StockValue = new FrmSkillMatrixReport();
            StockValue.WindowState = FormWindowState.Maximized;
            StockValue.Show();
            StockValue.BringToFront();

        }

        private void RbtnEmpopMap_Click(object sender, EventArgs e)
        {
            FrmEmployeeOperationMapping LeaveBalance = new FrmEmployeeOperationMapping();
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

       

        private void RbtnPermissionAppr_Click(object sender, EventArgs e)
        {
            FrmPermissionApproval LeaveBalance = new FrmPermissionApproval();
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

        private void RbtnLeaveRequestApproval_Click(object sender, EventArgs e)
        {
            FrmLeaveRequestApproval LeaveBalance = new FrmLeaveRequestApproval();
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

        private void RbnAtnPunchReport_Click(object sender, EventArgs e)
        {
            FrmAttendancePunchReport AttendancePunchReport = new FrmAttendancePunchReport();
            splitContainer1.Panel2.Controls.Clear();
            AttendancePunchReport.TopLevel = false;
            AttendancePunchReport.Parent = this.splitContainer1.Panel2;
            AttendancePunchReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AttendancePunchReport);
            AttendancePunchReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AttendancePunchReport.Width)) / 2), 0);
            AttendancePunchReport.WindowState = FormWindowState.Normal;
            AttendancePunchReport.StartPosition = FormStartPosition.CenterParent;
            AttendancePunchReport.Show();
            AttendancePunchReport.BringToFront();
        }

        private void RbtnODRequest_Click(object sender, EventArgs e)
        {
            FrmODRequestEmp AttendancePunchReport = new FrmODRequestEmp();
            splitContainer1.Panel2.Controls.Clear();
            AttendancePunchReport.TopLevel = false;
            AttendancePunchReport.Parent = this.splitContainer1.Panel2;
            AttendancePunchReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AttendancePunchReport);
            AttendancePunchReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AttendancePunchReport.Width)) / 2), 0);
            AttendancePunchReport.WindowState = FormWindowState.Normal;
            AttendancePunchReport.StartPosition = FormStartPosition.CenterParent;
            AttendancePunchReport.Show();
            AttendancePunchReport.BringToFront();
        }

        private void RbtnODApproval_Click(object sender, EventArgs e)
        {
            FrmODRequestEmpApproval AttendancePunchReport = new FrmODRequestEmpApproval();
            splitContainer1.Panel2.Controls.Clear();
            AttendancePunchReport.TopLevel = false;
            AttendancePunchReport.Parent = this.splitContainer1.Panel2;
            AttendancePunchReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AttendancePunchReport);
            AttendancePunchReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AttendancePunchReport.Width)) / 2), 0);
            AttendancePunchReport.WindowState = FormWindowState.Normal;
            AttendancePunchReport.StartPosition = FormStartPosition.CenterParent;
            AttendancePunchReport.Show();
            AttendancePunchReport.BringToFront();
        }

        private void RbtnApprovalStaus_Click(object sender, EventArgs e)
        {
            MdlAuto.UserProfileActivated = 0;

            FrmApprovalStatus FrmApprovalStatus = new FrmApprovalStatus();
            splitContainer1.Panel2.Controls.Clear();
            FrmApprovalStatus.TopLevel = false;
            FrmApprovalStatus.Parent = this.splitContainer1.Panel2;
            FrmApprovalStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmApprovalStatus);
            FrmApprovalStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmApprovalStatus.Width)) / 2), 0);
            FrmApprovalStatus.WindowState = FormWindowState.Normal;
            FrmApprovalStatus.StartPosition = FormStartPosition.CenterParent;
            FrmApprovalStatus.Show();
            FrmApprovalStatus.BringToFront();
        }

        private void rbtnPowerMaster_Click(object sender, EventArgs e)
        {

            PowerMaster PowerMaster = new PowerMaster();
            splitContainer1.Panel2.Controls.Clear();
            PowerMaster.TopLevel = false;
            PowerMaster.Parent = this.splitContainer1.Panel2;
            PowerMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PowerMaster);
            PowerMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PowerMaster.Width)) / 2), 0);
            PowerMaster.WindowState = FormWindowState.Normal;
            PowerMaster.StartPosition = FormStartPosition.CenterParent;
            PowerMaster.Show();
            PowerMaster.BringToFront();
        }

        private void RbtnWoOrderContactor_Click(object sender, EventArgs e)
        {
            ContractorRateCard WoOrderCnt = new ContractorRateCard();
            splitContainer1.Panel2.Controls.Clear();
            WoOrderCnt.TopLevel = false;
            WoOrderCnt.Parent = this.splitContainer1.Panel2;
            WoOrderCnt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WoOrderCnt);
            WoOrderCnt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WoOrderCnt.Width)) / 2), 0);
            WoOrderCnt.WindowState = FormWindowState.Normal;
            WoOrderCnt.StartPosition = FormStartPosition.CenterParent;
            WoOrderCnt.Show();
            WoOrderCnt.BringToFront();

        }

        private void RbtnEmployeeMasterUpload_Click(object sender, EventArgs e)
        {
            EmployeeMasterUpload MasterUpload = new EmployeeMasterUpload();
            splitContainer1.Panel2.Controls.Clear();
            MasterUpload.TopLevel = false;
            MasterUpload.Parent = this.splitContainer1.Panel2;
            MasterUpload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MasterUpload);
            MasterUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MasterUpload.Width)) / 2), 0);
            MasterUpload.WindowState = FormWindowState.Normal;
            MasterUpload.StartPosition = FormStartPosition.CenterParent;
            MasterUpload.Show();
            MasterUpload.BringToFront();
        }

        private void RbtnEmployeeMealCount_Click(object sender, EventArgs e)
        {
            EmployeeMealCount EmployeeMeal = new EmployeeMealCount();
            splitContainer1.Panel2.Controls.Clear();
            EmployeeMeal.TopLevel = false;
            EmployeeMeal.Parent = this.splitContainer1.Panel2;
            EmployeeMeal.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmployeeMeal);
            EmployeeMeal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmployeeMeal.Width)) / 2), 0);
            EmployeeMeal.WindowState = FormWindowState.Normal;
            EmployeeMeal.StartPosition = FormStartPosition.CenterParent;
            EmployeeMeal.Show();
            EmployeeMeal.BringToFront();
        }

        private void RbtnFoodDeduction1_Click(object sender, EventArgs e)
        {
            FoodDeduction FoodDeduction = new FoodDeduction();
            splitContainer1.Panel2.Controls.Clear();
            FoodDeduction.TopLevel = false;
            FoodDeduction.Parent = this.splitContainer1.Panel2;
            FoodDeduction.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FoodDeduction);
            FoodDeduction.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FoodDeduction.Width)) / 2), 0);
            FoodDeduction.WindowState = FormWindowState.Normal;
            FoodDeduction.StartPosition = FormStartPosition.CenterParent;
            FoodDeduction.Show();
            FoodDeduction.BringToFront();
        }

        private void RbtnFoodDeductionRpt_Click(object sender, EventArgs e)
        {

            FoodDeductionRpt FoodDeductionRpt = new FoodDeductionRpt();
            splitContainer1.Panel2.Controls.Clear();
            FoodDeductionRpt.TopLevel = false;
            FoodDeductionRpt.Parent = this.splitContainer1.Panel2;
            FoodDeductionRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FoodDeductionRpt);
            FoodDeductionRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FoodDeductionRpt.Width)) / 2), 0);
            FoodDeductionRpt.WindowState = FormWindowState.Normal;
            FoodDeductionRpt.StartPosition = FormStartPosition.CenterParent;
            FoodDeductionRpt.Show();
            FoodDeductionRpt.BringToFront();
        }

        private void RbtnSalaryProcessTrial_Click(object sender, EventArgs e)
        {
            FrmSalaryProcessTrial SalayProcesstrial = new FrmSalaryProcessTrial();
            splitContainer1.Panel2.Controls.Clear();
            //SalayProcess.TopLevel = false;
            //SalayProcess.Parent = this.splitContainer1.Panel2;
            //SalayProcess.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(SalayProcess);
            //SalayProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalayProcess.Width)) / 2), 0);
            SalayProcesstrial.WindowState = FormWindowState.Maximized;
            SalayProcesstrial.StartPosition = FormStartPosition.CenterParent;
            SalayProcesstrial.Show();
            SalayProcesstrial.BringToFront();
        }

        private void RbtnSalaryPay_Click(object sender, EventArgs e)
        {
            SalaryPay sa = new SalaryPay();
            splitContainer1.Panel2.Controls.Clear();
            sa.TopLevel = false;
            sa.Parent = this.splitContainer1.Panel2;
            sa.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(sa);
            sa.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(sa.Width)) / 2), 0);
            sa.WindowState = FormWindowState.Normal;
            sa.StartPosition = FormStartPosition.CenterParent;
            sa.Show();
            sa.BringToFront();
        }

        private void RbtnOTWeeklyReport_Click(object sender, EventArgs e)
        {

        }

        private void RbtnSalaryProcessManual_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("EmpOTWekDet", "views_MonthlyWeeklyOTSummary", "Reports\\SalaryMDINew.rpt", "EmployeeCode", "Employee Code", "Reports\\SalaryMDINew.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "OT Monthly Wise", 0);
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

        private void RbtnOTWagesReport_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OTWagesReport", "vw_OT_Wages_Report", "Reports\\OTWagesReport.rpt",
                "LocationCode", "Location Code",        // KeyFld changed to LocationCode
                "Reports\\OTWagesReport.rpt",
                "LocationName", "Location Name",        // KeyName changed to LocationName
                0, "FromDate", 0, 0, 0, "", "", "", "", 0, "OT Employee Wise", 1);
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

        private void ribbonButton1_Click_1(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("WeeklySplit", "vw_weeklyOT_Final4", "Reports\\WeeklysplitAmount5.rpt", "LocationCode", "Location Code", "Reports\\WeeklysplitAmount5.rpt", "", "", 0, "Week1", 0, 0, 0, "", "", "", "", 0, "Weekly Split", 1);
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

        private void RbtnWeeklySplitSumry_Click(object sender, EventArgs e)
        {
            FrmRepNew RepNew = new FrmRepNew();
            MdlAuto.EmployeeReport = 1;
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("WeeklySplitSummary", "RptWeek", "Reports\\WeeklySplitSummary.rpt", "LocationCode", "Location Code", "Reports\\WeeklySplitSummary.rpt", "", "", 0, "MonthNo", 0, 0, 0, "", "", "", "", 0, "Weekly Split Summary", 1);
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
