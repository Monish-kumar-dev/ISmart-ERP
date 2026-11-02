using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmPersonalMDIParent : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        int count = 0;
        bool Falg = false;

        //int TimeSheetApprovalCount = 0, LeaveReqApprovalCount = 0, LoanReqApprovalCount = 0, ResignationReqApprovalCount = 0,
        //    OTReqApprovalCount = 0, PermissionReqApprovalCount = 0, StatusCount = 0, SalaryProcessApprovalCount = 0,
        //    PurchaseOrderApprvalCount = 0, ProjectIntiApprvalCount = 0;

        DataTable dtField = new DataTable();
        DataTable PayrollDtData = new DataTable();
        DataRow PayrollDRow = null;

        FrmCreateAccount CreateAccount = new FrmCreateAccount();
        FrmLeaveRequestEmp LeaveRequest = new FrmLeaveRequestEmp();
        FrmLoanRequest LoanRequest = new FrmLoanRequest();
        FrmResignationForm ResignationForm = new FrmResignationForm();
        FrmLoginEmployee LogEmployee = new FrmLoginEmployee();
        FrmOverTimeRequest OverTimeRequest = new FrmOverTimeRequest();
        FrmPermissionRequest PermissionRequest = new FrmPermissionRequest();
        FrmChangePassword ChangePassword = new FrmChangePassword();
        //FrmWeeklyRpt WeeklyRpt = new FrmWeeklyRpt();
        FrmReport Report = new FrmReport();
        FrmEmployeeInOut EmployeeInOut = new FrmEmployeeInOut();

        public FrmPersonalMDIParent()
        {
            InitializeComponent();
            timer1.Interval = 1000;
            timer1.Start();
            toolStripLblTIme.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MMM/yyyy HH:mm:ss");
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        public DataTable MainItems()
        {
            PayrollDtData.Rows.Clear();
            PayrollDtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            PayrollDtData.Columns.Add(new DataColumn("Flag", typeof(string)));
            PayrollDtData.Columns.Add(new DataColumn("Parent", typeof(string)));
            List<TreeNode> myItems = new List<TreeNode>();
            foreach (TreeNode MenuItem in MenuTree.Nodes)
            {
                PayrollDRow = PayrollDtData.NewRow();
                PayrollDRow["ItemName"] = MenuItem.Text;
                PayrollDRow["Flag"] = "0";
                PayrollDRow["Parent"] = "Nil";
                PayrollDtData.Rows.Add(PayrollDRow);
                GetMenuItems(MenuItem, myItems);
            }
            return PayrollDtData;
        }

        private void GetMenuItems(TreeNode item, List<TreeNode> items)
        {
            foreach (TreeNode i in item.Nodes)
            {
                if (i is TreeNode)
                {
                    PayrollDRow = PayrollDtData.NewRow();
                    PayrollDRow["ItemName"] = i.Text;
                    PayrollDRow["Flag"] = "1";
                    PayrollDRow["Parent"] = item.Text;
                    PayrollDtData.Rows.Add(PayrollDRow);
                    GetMenuItems((TreeNode)i, items);
                }
            }
        }

        private void FrmPayrollMDIParent_Load(object sender, EventArgs e)
        {
            try
            {
                this.Text = "Personal Profile - " + MdlAuto.StrAccYear + "";
                this.splitContainer2.Panel2.AutoScroll = true;
                toolStripLblUserName.Text = (MdlAuto.StrLoginEmployeeCode + " - " + MdlAuto.StrLoginEmployeeName);
                SW.SWToolStripItemImg(TollStripPayroll, toolStripBtnLogOut, toolStripLblUserImage);
                //MenuTree.ExpandAll();
                //MenuTree.Nodes[0].Expand();
                ////int DefToolWidth = 1018;
                ////toolStripLblSpace.Width = toolStripLblSpace.Width + (TollStripPayroll.Width - DefToolWidth) + 100;

                ////dtField = BL.SelectFUserAccount(MdlAuto.StrUserName, "SelectProfile");
                ////if (dtField.Rows.Count > 0)
                ////{
                ////    List<TreeNode> myItems = new List<TreeNode>();
                ////    for (int i = 0; i < MenuTree.Nodes.Count; i++)
                ////    {
                ////        for (int j = 0; j < dtField.Rows.Count; j++)
                ////        {
                ////            count++;
                ////            if (MenuTree.Nodes[i].Text == (dtField.Rows[j]["MenuName"].ToString()) && count == Convert.ToInt16(dtField.Rows[j]["Count"]))
                ////            {
                ////                Falg = true;
                ////                count++;
                ////            }
                ////            count--;
                ////        }
                ////        if (Falg == false)
                ////        {
                ////            MenuTree.Nodes[i].Remove();
                ////            i--;
                ////        }
                ////        if (Falg == true)
                ////        {
                ////            Falg = false;
                ////            count++;
                ////            GetMenuItemsEnable(MenuTree.Nodes[i], myItems);
                ////            count = 0;
                ////        }
                ////    }
                ////}
                this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GetMenuItemsEnable(TreeNode item, List<TreeNode> items)
        {
            for (int i = 0; i < item.Nodes.Count; i++)
            {
                for (int j = 0; j < dtField.Rows.Count; j++)
                {
                    if (item.Nodes[i].Text == (dtField.Rows[j]["MenuName"].ToString()) && count == Convert.ToInt16(dtField.Rows[j]["Count"]))
                    {
                        Falg = true;
                        count++;
                    }
                }
                if (Falg == false)
                {
                    item.Nodes[i].Remove();
                    i--;
                }
                if (Falg == true)
                {
                    Falg = false;
                    GetMenuItemsEnable(item.Nodes[i], items);
                    count--;
                }
            }
        }

        private void NodeExists(TreeNode node, String key, String NewNode)
        {
            foreach (TreeNode subNode in node.Nodes)
            {
                if (subNode.Text == key)
                {
                    subNode.Nodes.Add(NewNode);
                }
                else if (subNode.Nodes.Count > 0)
                {
                    NodeExists(subNode, key, NewNode);
                }
            }
        }

        private void FrmPayrollMDIParent_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int IntCount = 0;
                foreach (Control c in splitContainer2.Panel1.Controls)
                {
                    if (c.Visible == true)
                    {
                        IntCount++;
                    }
                }
                if (IntCount == 0)
                {
                    SW.EscapeEvent(this, e);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ControlsMin()
        {
            LeaveRequest.Hide();
            LoanRequest.Hide();
            ResignationForm.Hide();
            LogEmployee.Hide();
            OverTimeRequest.Hide();
            PermissionRequest.Hide();
            ChangePassword.Hide();
           // WeeklyRpt.Hide();
            Report.Hide();
            EmployeeInOut.Hide();
        }

        private void MenuTree_AfterSelect(object sender, TreeViewEventArgs e)
        {
            try
            {
                if (MenuTree.SelectedNode.Text == "Create User")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    CreateAccount.MdiParent = this;
                    CreateAccount.TopLevel = false;
                    CreateAccount.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(CreateAccount);
                    CreateAccount.WindowState = FormWindowState.Normal;
                    CreateAccount.Show();
                    CreateAccount.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Loan Request")
                {
                    String EmployeeCode=SW.SWGet_Name("EmployeeCode","Tbl_LoginDetails","UserName",MdlAuto.StrUserName);
                    DateTime DateofJoin = Convert.ToDateTime(SW.SWGet_Name("DateOfJoin", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode));
                    if (DateofJoin.AddYears(1) < DateTime.Now)
                    {
                        ControlsMin();
                        splitContainer2.Panel2.Controls.Clear();
                        LoanRequest.MdiParent = this;
                        LoanRequest.TopLevel = false;
                        LoanRequest.Dock = DockStyle.None;
                        splitContainer2.Panel2.Controls.Add(LoanRequest);
                        LoanRequest.WindowState = FormWindowState.Normal;
                        LoanRequest.Show();
                        LoanRequest.BringToFront();
                        this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];                      
                    }
                    else
                    {
                        MessageBox.Show("Minimum 1 Year Experience Requried", CompanyName);
                    }
                }
                else if (MenuTree.SelectedNode.Text == "Employee Profile")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    LogEmployee.MdiParent = this;
                    LogEmployee.TopLevel = false;
                    LogEmployee.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(LogEmployee);
                    LogEmployee.WindowState = FormWindowState.Normal;
                    LogEmployee.Show();
                    LogEmployee.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Encryption")
                {
                    ControlsMin();
                    Form1 frmform1 = new Form1();
                    splitContainer2.Panel2.Controls.Clear();
                    frmform1.MdiParent = this;
                    frmform1.TopLevel = false;
                    frmform1.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(frmform1);
                    frmform1.WindowState = FormWindowState.Normal;
                    frmform1.Show();
                    frmform1.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Resignation Form")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    ResignationForm.MdiParent = this;
                    ResignationForm.TopLevel = false;
                    ResignationForm.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(ResignationForm);
                    ResignationForm.WindowState = FormWindowState.Normal;
                    ResignationForm.Show();
                    ResignationForm.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "OT Form")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    OverTimeRequest.MdiParent = this;
                    OverTimeRequest.TopLevel = false;
                    OverTimeRequest.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(OverTimeRequest);
                    OverTimeRequest.WindowState = FormWindowState.Normal;
                    OverTimeRequest.Show();
                    OverTimeRequest.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Permission Form")
                {
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    con = SW.SwotConnection();
                    con.Open();
                    String _sql = "select count(*) Counts from ViwPermiossionDet where EmployeeCode='" + EmployeeCode + "' and Month(RequestDate)=Month(GetDate()) and ApprovalStatus='Pending'";
                    cmd = new SqlCommand(_sql, con);
                    int _PndCounts = Convert.ToInt32(cmd.ExecuteScalar());
                    con.Close();
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    PermissionRequest.MdiParent = this;
                    PermissionRequest.TopLevel = false;
                    PermissionRequest.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(PermissionRequest);
                    PermissionRequest.WindowState = FormWindowState.Normal;
                    PermissionRequest.Show();
                    PermissionRequest.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                    if (_PndCounts > 0)
                    {
                        MessageBox.Show("You have " + _PndCounts + " permission request pending", CompanyName);
                    }
                }
                else if (MenuTree.SelectedNode.Text == "Daily Time Sheet")
                {
                    //FrmDailyTimeSheetDayEnd DailyTimeSheetDayEnd = new FrmDailyTimeSheetDayEnd();
                    //ControlsMin();
                    //splitContainer2.Panel2.Controls.Clear();
                    //DailyTimeSheetDayEnd.MdiParent = this;
                    //DailyTimeSheetDayEnd.TopLevel = false;
                    //DailyTimeSheetDayEnd.Dock = DockStyle.None;
                    //splitContainer2.Panel2.Controls.Add(DailyTimeSheetDayEnd);
                    //DailyTimeSheetDayEnd.WindowState = FormWindowState.Normal;
                    //DailyTimeSheetDayEnd.Show();
                    //DailyTimeSheetDayEnd.BringToFront();
                    //this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Change Password")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    ChangePassword.MdiParent = this;
                    ChangePassword.TopLevel = false;
                    ChangePassword.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(ChangePassword);
                    ChangePassword.WindowState = FormWindowState.Normal;
                    ChangePassword.Show();
                    ChangePassword.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Current Salary")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    DtDataSelect = BL.SelectCurrentSalary(EmployeeCode, MdlAuto.StrAccYear);

                    String strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + EmployeeCode + "')";

                    FrmRptView frmreport1 = new FrmRptView("Reports//CurrentSalary.rpt", strFormula, "Bt", "", "", 0, "");
                    frmreport1.Show();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Weekly Time Sheet Details")
                {
                    ControlsMin();
                    //splitContainer2.Panel2.Controls.Clear();
                    //WeeklyRpt.MdiParent = this;
                    //WeeklyRpt.TopLevel = false;
                    //WeeklyRpt.Dock = DockStyle.None;
                    //splitContainer2.Panel2.Controls.Add(WeeklyRpt);
                    //WeeklyRpt.WindowState = FormWindowState.Normal;
                    //WeeklyRpt.Show();
                    //WeeklyRpt.BringToFront();
                    //this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Daily Time Sheet Details")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    ReportAssign("RptDailyTimeSheet", "Tbl_DailyTimeSheetHt", "Reports\\DailyTimeSheet.rpt", "", "", "Reports\\DailyTimeSheet.rpt", "", "", 0, "WorkedDate", 0, 0, 0, "", "", "", "", 0, "Daily TIme Sheet", 1);
                    Report.MdiParent = this;
                    Report.TopLevel = false;
                    Report.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(Report);
                    Report.WindowState = FormWindowState.Normal;
                    Report.Show();
                    Report.BringToFront();
                    Report.FormActivated();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Attendance Details")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    ReportAssign("AttendanceDetailsEmp", "ViwEmployeeAttendanceDet", "Reports\\AttendanceEmployee.rpt", "EmployeeCode", "Employee Code", "Reports\\AttendanceEmployee.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Attendance Details", 1);
                    Report.MdiParent = this;
                    Report.TopLevel = false;
                    Report.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(Report);
                    Report.WindowState = FormWindowState.Normal;
                    Report.Show();
                    Report.BringToFront();
                    Report.FormActivated();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "OT Claim")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    ReportAssign("OTClaimEmp", "ViwOTClaim", "Reports\\OTClaim.rpt", "EmployeeCode", "Employee Code", "Reports\\OTClaim.rpt", "", "", 0, "AttendanceDate", 0, 0, 0, "", "", "", "", 0, "OT Claim", 1);
                    Report.MdiParent = this;
                    Report.TopLevel = false;
                    Report.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(Report);
                    Report.WindowState = FormWindowState.Normal;
                    Report.Show();
                    Report.BringToFront();
                    Report.FormActivated();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
                else if (MenuTree.SelectedNode.Text == "Employee IN OUT Details")
                {
                    ControlsMin();
                    splitContainer2.Panel2.Controls.Clear();
                    EmployeeInOut.MdiParent = this;
                    EmployeeInOut.TopLevel = false;
                    EmployeeInOut.Dock = DockStyle.None;
                    splitContainer2.Panel2.Controls.Add(EmployeeInOut);
                    EmployeeInOut.WindowState = FormWindowState.Normal;
                    EmployeeInOut.Show();
                    EmployeeInOut.BringToFront();
                    this.MenuTree.SelectedNode = this.MenuTree.Nodes[0];
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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

        private void FrmPayrollMDIParent_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    timer1.Stop();
                    Environment.Exit(0);
                }
                foreach (Control ReportControls in this.splitContainer2.Panel2.Controls)
                {
                    if (ReportControls.Name == "FrmReport")
                    {
                        this.splitContainer2.Panel2.Controls.Clear();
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

        private void FrmPayrollMDIParent_FormClosed(object sender, FormClosedEventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LnkLblApprovals_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                if (MdlAuto.StrApprovalCount > 0)
                {
                    //FrmApprovalListMain ApprovalList = new FrmApprovalListMain();
                    //ApprovalList.Show();
                    //ApprovalList.BringToFront();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void toolStripBtnLogOut_Click(object sender, EventArgs e)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                Environment.Exit(0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ApprovalList()
        {
            //DataSet ApprovalDS = new DataSet();
            //String EmployeeCode = "";
            //String WeekNo;
            //EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //DateTimeFormatInfo dfi = DateTimeFormatInfo.CurrentInfo;
            //Calendar cal = dfi.Calendar;
            //WeekNo = cal.GetWeekOfYear(SW.SWDateNow(), dfi.CalendarWeekRule, dfi.FirstDayOfWeek).ToString();
            //ApprovalDS = BL.GetAllApprovalList(EmployeeCode, Convert.ToInt16(WeekNo) - 1);
            //DataTable TimeSheetDtData = new DataTable();
            //DataTable LeaveReqDtData = new DataTable();
            //DataTable LoanReqDtData = new DataTable();
            //DataTable ResignationReqDtData = new DataTable();
            //DataTable OTReqDtData = new DataTable();
            //DataTable PermissionReqDtData = new DataTable();
            //DataTable SalaryProcessDtData = new DataTable();
            //DataTable PurchaseOrderDtData = new DataTable();
            //DataTable ProjectIntirDtData = new DataTable();
            //TimeSheetDtData = ApprovalDS.Tables[0];
            //LeaveReqDtData = ApprovalDS.Tables[1];
            //LoanReqDtData = ApprovalDS.Tables[2];
            //ResignationReqDtData = ApprovalDS.Tables[3];
            //OTReqDtData = ApprovalDS.Tables[4];
            //PermissionReqDtData = ApprovalDS.Tables[5];
            //SalaryProcessDtData = ApprovalDS.Tables[6];
            //PurchaseOrderDtData = ApprovalDS.Tables[7];
            //ProjectIntirDtData = ApprovalDS.Tables[8];
            //DataView TimeSheetApprovaldv = new DataView(TimeSheetDtData, "PendingStatus = 'Pending'", "PendingStatus", DataViewRowState.CurrentRows);
            //DataView LeaveApprovaldv = new DataView(LeaveReqDtData, "PendingStatus = 'Pending'", "LeaveRequestNo", DataViewRowState.CurrentRows);
            //DataView LoanApprovaldv = new DataView(LoanReqDtData, "PendingStatus = 'Pending'", "LoanRequestNo", DataViewRowState.CurrentRows);
            //DataView ResignationApprovaldv = new DataView(ResignationReqDtData, "PendingStatus = 'Pending'", "ResignationNo", DataViewRowState.CurrentRows);
            //DataView OTApprovaldv = new DataView(OTReqDtData, "PendingStatus = 'Pending'", "OTFormNo", DataViewRowState.CurrentRows);
            //DataView PermissionApprovaldv = new DataView(PermissionReqDtData, "PendingStatus = 'Pending'", "RequestNo", DataViewRowState.CurrentRows);
            //DataView SalaryProcessdv = new DataView(SalaryProcessDtData, "PendingStatus = 'Pending'", "PMonth", DataViewRowState.CurrentRows);
            //DataView PurchaseOrderdv = new DataView(PurchaseOrderDtData, "PendingStatus = 'Pending'", "PurchaseOrderNo", DataViewRowState.CurrentRows);
            //DataView ProjectIntirdv = new DataView(ProjectIntirDtData, "PendingStatus = 'Pending'", "PINNo", DataViewRowState.CurrentRows);
            //TimeSheetApprovalCount = TimeSheetApprovaldv.Count;
            //LeaveReqApprovalCount = LeaveApprovaldv.Count;
            //LoanReqApprovalCount = LoanApprovaldv.Count;
            //ResignationReqApprovalCount = ResignationApprovaldv.Count;
            //OTReqApprovalCount = OTApprovaldv.Count;
            //PermissionReqApprovalCount = PermissionApprovaldv.Count;
            //SalaryProcessApprovalCount = SalaryProcessdv.Count;
            //PurchaseOrderApprvalCount = PurchaseOrderdv.Count;
            //ProjectIntiApprvalCount = ProjectIntirdv.Count;
            //LnkLblApprovals.Text = "Approvals(" + (TimeSheetApprovalCount + LeaveReqApprovalCount + LoanReqApprovalCount + ResignationReqApprovalCount + OTReqApprovalCount + PermissionReqApprovalCount + SalaryProcessApprovalCount + PurchaseOrderApprvalCount + ProjectIntiApprvalCount) + ")";
        }

        private void RequestStstus()
        {
            //DataSet RequestDS = new DataSet();
            //String EmployeeCode = "";
            //EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //RequestDS = BL.GetAllApprovalStatus(EmployeeCode);
            //DataTable ReqDtData = new DataTable();
            //ReqDtData = RequestDS.Tables[0];
            //DataView ReqDtDatadv = new DataView(ReqDtData, "", "RequestNo", DataViewRowState.CurrentRows);
            //StatusCount = ReqDtDatadv.Count;
            //LnkLblStatus.Text = "Status(" + (StatusCount) + ")";
        }

        private void FrmPersonalMDIParent_Activated(object sender, EventArgs e)
        {
            try
            {
                //if (System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable())
                //{
                //    ApprovalList();
                //    RequestStstus();
                //}
                //if (MenuTree.SelectedNode.Text == "Weekly Time Sheet Details")
                //{
                //    ReportAssign("WeeklyTimeSheet", "Tbl_WeeklyTimeSheetHt", "Reports\\WeeklyTimeSheet.rpt", "Employee Code", "Employee Code", "Reports\\WeeklyTimeSheet.rpt", "", "", 0, "EntryDate", 0, 0, 0, "", "", "", "", 0, "Weekly Time Sheet", 0);
                //}
                LnkLblApprovals.Text = "Approvals(" + MdlAuto.StrApprovalCount + ")";
                LnkLblStatus.Text = "Status(" + (MdlAuto.StrStatusCount) + ")";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LnkLblStatus_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                if (MdlAuto.StrStatusCount > 0)
                {
                    //FrmApprovalStatus ApprovalStatus = new FrmApprovalStatus();
                    //ApprovalStatus.Show();
                    //ApprovalStatus.BringToFront();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnStatus_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrStatusCount > 0)
                {
                    //FrmApprovalStatus ApprovalStatus = new FrmApprovalStatus();
                    //ApprovalStatus.Show();
                    //ApprovalStatus.BringToFront();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnApproval_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrApprovalCount > 0)
                {
                    //FrmApprovalListMain ApprovalList = new FrmApprovalListMain();
                    //ApprovalList.Show();
                    //ApprovalList.BringToFront();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPersonalMDIParent_Resize(object sender, EventArgs e)
        {
            try
            {
                foreach (Control ReportControls in this.splitContainer2.Panel2.Controls)
                {
                    if (ReportControls.Name == "FrmReport")
                    {
                        this.splitContainer2.Panel2.Controls.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void timer1_Tick(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        toolStripLblTIme.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MMM/yyyy HH:mm:ss");
        //        //int Mins = SW.SWDateNow().Minute;
        //        //if (Mins % 5 == 0)
        //        //{
        //        //    if (System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable())
        //        //    {
        //        //        ApprovalList();
        //        //        RequestStstus();
        //        //    }
        //        //}
        //        LnkLblApprovals.Text = "Approvals(" + MdlAuto.StrApprovalCount + ")";
        //        LnkLblStatus.Text = "Status(" + MdlAuto.StrStatusCount + ")";
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
    }
}
