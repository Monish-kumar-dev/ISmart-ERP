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
    public partial class FrmHRMSPayrollMDInew : Form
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
        public FrmHRMSPayrollMDInew()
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

                        if (RbnPayroll.Tabs[i].Groups[0].Items[j].Name == "RbtnLeave")
                        {
                          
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
                for (int i = 0; i <= RbnPayroll.Tabs.Count - 1; i++)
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

    
  

 
        private void RbtnLoan_Click(object sender, EventArgs e)
        {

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



        private void RbnBtnResigFrm_Click(object sender, EventArgs e)
        {

        }

        private void RbnBtnRsigApp_Click(object sender, EventArgs e)
        {

        }

        private void RbnBtnFandF_Click(object sender, EventArgs e)
        {

        }

 

        private void RbnBtnForm25_Click(object sender, EventArgs e)
        {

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

        private void RbtnCompany_Click(object sender, EventArgs e)
        {
            FrmCompanyProfile CompProf = new FrmCompanyProfile();
            splitContainer1.Panel2.Controls.Clear();
            CompProf.TopLevel = false;
            CompProf.Parent = this.splitContainer1.Panel2;
            CompProf.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CompProf);
            CompProf.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CompProf.Width)) / 2), 0);
            CompProf.WindowState = FormWindowState.Normal;
            CompProf.StartPosition = FormStartPosition.CenterParent;
            CompProf.Show();
            CompProf.BringToFront();

        }

        private void RbtnInterviewFactor_Click(object sender, EventArgs e)
        {

            FrmInterviewFactors InterviewFactor = new FrmInterviewFactors();
            splitContainer1.Panel2.Controls.Clear();
            InterviewFactor.TopLevel = false;
            InterviewFactor.Parent = this.splitContainer1.Panel2;
            InterviewFactor.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InterviewFactor);
            InterviewFactor.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InterviewFactor.Width)) / 2), 0);
            InterviewFactor.WindowState = FormWindowState.Normal;
            InterviewFactor.StartPosition = FormStartPosition.CenterParent;
            InterviewFactor.Show();
            InterviewFactor.BringToFront();


        }

        private void RbtnAsesmntCon_Click(object sender, EventArgs e)
        {

            FrmAssesmentConDetails Assesmentconfdetails = new FrmAssesmentConDetails();
            splitContainer1.Panel2.Controls.Clear();
            Assesmentconfdetails.TopLevel = false;
            Assesmentconfdetails.Parent = this.splitContainer1.Panel2;
            Assesmentconfdetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Assesmentconfdetails);
            Assesmentconfdetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Assesmentconfdetails.Width)) / 2), 0);
            Assesmentconfdetails.WindowState = FormWindowState.Normal;
            Assesmentconfdetails.StartPosition = FormStartPosition.CenterParent;
            Assesmentconfdetails.Show();
            Assesmentconfdetails.BringToFront();

        }

        private void RbtnTerms_Click(object sender, EventArgs e)
        {

            Frmterms Terms = new Frmterms();
            splitContainer1.Panel2.Controls.Clear();
            Terms.TopLevel = false;
            Terms.Parent = this.splitContainer1.Panel2;
            Terms.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Terms);
            Terms.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Terms.Width)) / 2), 0);
            Terms.WindowState = FormWindowState.Normal;
            Terms.StartPosition = FormStartPosition.CenterParent;
            Terms.Show();
            Terms.BringToFront();

        }

        private void RbtnConfirmation_Click(object sender, EventArgs e)
        {
            {

                Frmconfirmation Confirmation = new Frmconfirmation();
                splitContainer1.Panel2.Controls.Clear();
                Confirmation.TopLevel = false;
                Confirmation.Parent = this.splitContainer1.Panel2;
                Confirmation.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(Confirmation);
                Confirmation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Confirmation.Width)) / 2), 0);
                Confirmation.WindowState = FormWindowState.Normal;
                Confirmation.StartPosition = FormStartPosition.CenterParent;
                Confirmation.Show();
                Confirmation.BringToFront();

            }

        }

        private void RbtnServiceCertifcate_Click(object sender, EventArgs e)
        {

            {

                FrmService  service = new FrmService();
                splitContainer1.Panel2.Controls.Clear();
                service.TopLevel = false;
                service.Parent = this.splitContainer1.Panel2;
                service.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(service);
                service.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(service.Width)) / 2), 0);
                service.WindowState = FormWindowState.Normal;
                service.StartPosition = FormStartPosition.CenterParent;
                service.Show();
                service.BringToFront();

            }

        }

        private void RbtnOfferletter_Click(object sender, EventArgs e)
        {
            {

                FrmOfferLetter offer = new FrmOfferLetter();
                splitContainer1.Panel2.Controls.Clear();
                offer.TopLevel = false;
                offer.Parent = this.splitContainer1.Panel2;
                offer.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(offer);
                offer.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(offer.Width)) / 2), 0);
                offer.WindowState = FormWindowState.Normal;
                offer.StartPosition = FormStartPosition.CenterParent;
                offer.Show();
                offer.BringToFront();

            }

        }

        private void RbtnJoinLetter_Click(object sender, EventArgs e)
        {
            {

                FrmJoining joinltr = new FrmJoining();
                splitContainer1.Panel2.Controls.Clear();
                joinltr.TopLevel = false;
                joinltr.Parent = this.splitContainer1.Panel2;
                joinltr.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(joinltr);
                joinltr.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(joinltr.Width)) / 2), 0);
                joinltr.WindowState = FormWindowState.Normal;
                joinltr.StartPosition = FormStartPosition.CenterParent;
                joinltr.Show();
                joinltr.BringToFront();

            }

        }

        private void RbtnCallLetter_Click(object sender, EventArgs e)
        {
            {

                FrmCallLetter CallLetter = new FrmCallLetter();
                splitContainer1.Panel2.Controls.Clear();
                CallLetter.TopLevel = false;
                CallLetter.Parent = this.splitContainer1.Panel2;
                CallLetter.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(CallLetter);
                CallLetter.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CallLetter.Width)) / 2), 0);
                CallLetter.WindowState = FormWindowState.Normal;
                CallLetter.StartPosition = FormStartPosition.CenterParent;
                CallLetter.Show();
                CallLetter.BringToFront();

            }

        }

        private void RbtnInduction_Click(object sender, EventArgs e)
        {

            {

                FrmInduction Induct = new FrmInduction();
                splitContainer1.Panel2.Controls.Clear();
                Induct.TopLevel = false;
                Induct.Parent = this.splitContainer1.Panel2;
                Induct.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(Induct);
                Induct.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Induct.Width)) / 2), 0);
                Induct.WindowState = FormWindowState.Normal;
                Induct.StartPosition = FormStartPosition.CenterParent;
                Induct.Show();
                Induct.BringToFront();

            }

        }

        private void RbtnInterviewprocss_Click(object sender, EventArgs e)
        {
            {

                FrmInterviewProcess Interviewprcs = new FrmInterviewProcess();
                splitContainer1.Panel2.Controls.Clear();
                Interviewprcs.TopLevel = false;
                Interviewprcs.Parent = this.splitContainer1.Panel2;
                Interviewprcs.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(Interviewprcs);
                Interviewprcs.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Interviewprcs.Width)) / 2), 0);
                Interviewprcs.WindowState = FormWindowState.Normal;
                Interviewprcs.StartPosition = FormStartPosition.CenterParent;
                Interviewprcs.Show();
                Interviewprcs.BringToFront();

            }

        }

        private void RbtnPerformance_Click(object sender, EventArgs e)
        {
            {

                FrmPerformance Appraisal = new FrmPerformance();
                splitContainer1.Panel2.Controls.Clear();
                Appraisal.TopLevel = false;
                Appraisal.Parent = this.splitContainer1.Panel2;
                Appraisal.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(Appraisal);
                Appraisal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Appraisal.Width)) / 2), 0);
                Appraisal.WindowState = FormWindowState.Normal;
                Appraisal.StartPosition = FormStartPosition.CenterParent;
                Appraisal.Show();
                Appraisal.BringToFront();

            }

        }

        private void RbtnOverTime_Click(object sender, EventArgs e)
        {

        }

        private void RbtnLoan_Click_1(object sender, EventArgs e)
        {

        }

        private void RbnCall_Click(object sender, EventArgs e)
        {
            
   
       
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CallLetter", "Tbl_CallLetter", "Reports\\CallLetter.rpt", "CallLetterNo", "CallLetter No", "Reports\\CallLetter.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "CallLetter", 0);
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

        private void ribbonSplitButton2_Click(object sender, EventArgs e)
        {

        }

        private void Rbtnoffer_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OfferLetter", "Tbl_OfferLetter", "Reports\\OfferLetter.rpt", "InterViewNo", "InterView No", "Reports\\OfferLetter.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "OfferLetter", 0);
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

        private void RbtnConfirmationrpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ConfirmationLetter", "Tbl_Confirmationltr", "Reports\\ConfirmationLetter.rpt", "EntryNo", "Entry No", "Reports\\ConfirmationLetter.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "ConfirmationLetter", 0);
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

     
        private void RbtnAssFact_Click(object sender, EventArgs e)
        {
            FrmIAssesmentFactors Factors = new FrmIAssesmentFactors();
            splitContainer1.Panel2.Controls.Clear();
            Factors.TopLevel = false;
            Factors.Parent = this.splitContainer1.Panel2;
            Factors.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Factors);
            Factors.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Factors.Width)) / 2), 0);
            Factors.WindowState = FormWindowState.Normal;
            Factors.StartPosition = FormStartPosition.CenterParent;
            Factors.Show();
            Factors.BringToFront();


        }

        private void RbtnAssesCon_Click(object sender, EventArgs e)
        {
            FrmAssesmentConDetails Assesmentconfdetails = new FrmAssesmentConDetails();
            splitContainer1.Panel2.Controls.Clear();
            Assesmentconfdetails.TopLevel = false;
            Assesmentconfdetails.Parent = this.splitContainer1.Panel2;
            Assesmentconfdetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Assesmentconfdetails);
            Assesmentconfdetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Assesmentconfdetails.Width)) / 2), 0);
            Assesmentconfdetails.WindowState = FormWindowState.Normal;
            Assesmentconfdetails.StartPosition = FormStartPosition.CenterParent;
            Assesmentconfdetails.Show();
            Assesmentconfdetails.BringToFront();


        }

        private void RbtnApprasialFactor_Click(object sender, EventArgs e)
        {
            FrmIAppraisalFactors AppraisalFactor = new FrmIAppraisalFactors();
            splitContainer1.Panel2.Controls.Clear();
            AppraisalFactor.TopLevel = false;
            AppraisalFactor.Parent = this.splitContainer1.Panel2;
            AppraisalFactor.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AppraisalFactor);
            AppraisalFactor.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AppraisalFactor.Width)) / 2), 0);
            AppraisalFactor.WindowState = FormWindowState.Normal;
            AppraisalFactor.StartPosition = FormStartPosition.CenterParent;
            AppraisalFactor.Show();
            AppraisalFactor.BringToFront();



        }

        private void RbtnQuestionaries_Click(object sender, EventArgs e)
        {
            FrmQuestionaries Questons = new FrmQuestionaries();
            splitContainer1.Panel2.Controls.Clear();
            Questons.TopLevel = false;
            Questons.Parent = this.splitContainer1.Panel2;
            Questons.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Questons);
            Questons.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Questons.Width)) / 2), 0);
            Questons.WindowState = FormWindowState.Normal;
            Questons.StartPosition = FormStartPosition.CenterParent;
            Questons.Show();
            Questons.BringToFront();

        }

        private void RbtnAssConFact_Click(object sender, EventArgs e)
        {
            FrmIAssesmentConFactors AssesmentConfidential = new FrmIAssesmentConFactors();
            splitContainer1.Panel2.Controls.Clear();
            AssesmentConfidential.TopLevel = false;
            AssesmentConfidential.Parent = this.splitContainer1.Panel2;
            AssesmentConfidential.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AssesmentConfidential);
            AssesmentConfidential.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AssesmentConfidential.Width)) / 2), 0);
            AssesmentConfidential.WindowState = FormWindowState.Normal;
            AssesmentConfidential.StartPosition = FormStartPosition.CenterParent;
            AssesmentConfidential.Show();
            AssesmentConfidential.BringToFront();


        }

        private void RbtnJoiningLetter_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("JoiningLetter", "Tbl_JoinLetter", "Reports\\JoiningLetter.rpt", "EntryNo", "Entry No", "Reports\\JoiningLetter.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "JoiningLetter", 0);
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

        private void RbtnServiceCertificate_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ServiceCertificate", "Tbl_ServiceCertificate", "Reports\\Service Certificate.rpt", "EntryNo", "Entry No", "Reports\\Service Certificate.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "ServiceCertificate", 0);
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

        private void Rbtnprogram_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Inductionprogram", "Tbl_InductionHt", "Reports\\InductionProgram.rpt", "EntryNo", "Entry No", "Reports\\InductionProgram.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Inductionprogram", 0);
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

        private void RbtnInterview_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("InterviewPerformance", "Tbl_InterviewPrcsHd", "Reports\\InterviewPerformance.rpt", "EntryNo", "Entry No", "Reports\\InterviewPerformance.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "InterviewPerformance", 0);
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

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PerformanceAppraisal", "Tbl_PerformanceApp", "Reports\\PerformanceAppraisal.rpt", "EntryNo", "Entry No", "Reports\\PerformanceAppraisal.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "PerformanceAppraisal", 0);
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
    }
}

