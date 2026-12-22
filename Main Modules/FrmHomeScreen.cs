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
    public partial class FrmHomeScreen : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        int TimeSheetApprovalCount = 0, LeaveReqApprovalCount = 0, LoanReqApprovalCount = 0, ResignationReqApprovalCount = 0,
            OTReqApprovalCount = 0, PermissionReqApprovalCount = 0, StatusCount = 0, SalaryProcessApprovalCount = 0,
            PurchaseOrderApprvalCount = 0, ProjectIntiApprvalCount = 0;

        DataTable dtField = new DataTable();

       
        //FrmPayrollMDIN Payroll = new FrmPayrollMDIN();
        //FrmPurchaseMDI Purchase = new FrmPurchaseMDI();
        FrmPurchaseMDInew Purchase = new FrmPurchaseMDInew();
        //FrmOrderProcessMDI Sales = new FrmOrderProcessMDI();
        FrmOrderProcessMDInew Sales = new FrmOrderProcessMDInew();
      //  FrmAccountMDI Accounts = new FrmAccountMDI();
        //FrmStoresMDI Stores = new FrmStoresMDI();
        FrmStoresMDInew Stores = new FrmStoresMDInew();
        //FrmProductionMDI Production = new FrmProductionMDI();
        frmProductionMDInew Production = new frmProductionMDInew();
       // FrmQualityMDI Quality = new FrmQualityMDI();
        FrmPersonalMDIParent Personal = new FrmPersonalMDIParent();


        public FrmHomeScreen()
        {
            InitializeComponent();
            // Build after Load has applied the existing module permissions.
            Shown += delegate
            {
                var workspace = new ModuleWorkspace(this, toolStripLblUserName.Text,
                    delegate { toolStripBtnSignOut.PerformClick(); });
                workspace.Add(BtnPurchase, "Purchase", "Supply chain", BtnPurchase_Click);
                workspace.Add(BtnStores, "Stores", "Supply chain", BtnStores_Click);
                workspace.Add(BtnProduction, "Production", "Operations", BtnProduction_Click);
                workspace.Add(BtnQuality, "Quality", "Operations", BtnQuality_Click);
                workspace.Add(BtnSales, "Order process", "Sales", BtnSales_Click);
                workspace.Add(BtnAccounts, "Accounts", "Finance", BtnAccounts_Click);
                workspace.Add(BtnPayroll, "Payroll", "People", BtnPayroll_Click);
                workspace.Add(BtnTimeShhet, "Time sheets", "People", BtnTimeShhet_Click);
                workspace.Add(BtnPersonalProfile, "Personal profile", "People", BtnPersonalProfile_Click);
                workspace.Add(BtnApproval, "Approvals", "Requests", BtnApproval_Click);
                workspace.Add(BtnStatus, "Status", "Requests", BtnStatus_Click);
                workspace.ShowWorkspace();
            };
            //timer1.Interval = 1000;
            //timer1.Start();
            toolStripLblTIme.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MMM/yyyy HH:mm:ss");
          
            //if (System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable())
            //{
            //    ApprovalList();
            //    RequestStstus();
            //}
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
       // private int WM_QUERYENDSESSION = 0x11;

        //protected override void WndProc(ref Message m)
        //{
        //    if (m.Msg == WM_NCLBUTTONDBLCLK)
        //    {
        //        m.Result = IntPtr.Zero;
        //        return;
        //    }
        //    else if (m.Msg == WM_SYSCOMMAND)
        //    {
        //        int command = m.WParam.ToInt32() & 0xfff0;
        //        if (command == SC_MOVE)
        //            return;
        //    }
        //    else if (m.Msg.Equals(WM_QUERYENDSESSION))
        //    {
        //        con = SW.SwotConnection();
        //        con.Open();
        //        cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
        //        TheReader = cmd.ExecuteReader();
        //        TheReader.Close();
        //        con.Close();
        //        Environment.Exit(0);
        //    }
        //    base.WndProc(ref m);
        //}

        private const int CP_NOCLOSE_BUTTON = 0x200;
        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams myCp = base.CreateParams;
                myCp.ClassStyle = myCp.ClassStyle | CP_NOCLOSE_BUTTON;
                return myCp;
            }
        }

        private void FrmHomeScreen_Load(object sender, EventArgs e)
        {
            try
            {
                string aPath = null;
                string aName = null;

                aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

                aPath = System.IO.Path.GetDirectoryName(aName);
                aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
                aPath = aName;

                toolStripLblUserName.Text =(MdlAuto.StrLoginEmployeeCode + " - " + MdlAuto.StrLoginEmployeeName);
                //toolStripLblUserName.Text = (MdlAuto.StrLoginEmployeeCode + '-' + MdlAuto.StrLoginEmployeeName + " " + MdlAuto.StrLoginDesignationName);
                toolStripLblUserImage.Image = new Bitmap(aPath + "User.jpg");
                toolStripBtnSignOut.Image = new Bitmap(aPath + "LogOut.jpeg");
                toolStripHome.ImageScalingSize = new Size(40, 40);


                int DefaultWidth = 1024, CurrentWidth = 0, WidthDiff = 0;
                CurrentWidth = this.Width;
                WidthDiff = CurrentWidth - DefaultWidth;

                //int DefToolWidth = 1018;

                int DefaultHeight = 768, CurrentHeight = 0, HeightDiff = 0;
                CurrentHeight = this.Height;
                HeightDiff = CurrentHeight - DefaultHeight;
                var FormControls = from Control control in this.Controls
                                   orderby control.TabIndex
                                   select control;


                foreach (Control AllControl in FormControls)
                {
                    Point locationOnForm = AllControl.FindForm().PointToClient(
                     AllControl.Parent.PointToScreen(AllControl.Location));
                    //AllControl.Width = AllControl.Width + (WidthDiff / 9);
                    //AllControl.Height = AllControl.Height + (HeightDiff / 2);
                    //if (DefaultWidth < WidthDiff)
                    //{
                    AllControl.Location = new Point(locationOnForm.X + (WidthDiff / 2), locationOnForm.Y);
                    //}
                    //else
                    //{
                    //    AllControl.Location = new Point(locationOnForm.X - (WidthDiff / 9), locationOnForm.Y);
                    //}

                    //System.Drawing.Drawing2D.GraphicsPath myGraphicsPath2 = new System.Drawing.Drawing2D.GraphicsPath();

                    //myGraphicsPath2.AddEllipse(3, 3, 150, 150);

                    //BtnSales.Region = new Region(myGraphicsPath2);
                }
                toolStripLblSpace.Width = toolStripLblSpace.Width + (toolStripHome.Width - 1024) + 100;


                dtField = BL.SelectFUserAccount(MdlAuto.StrUserName, "Select");
                if (dtField.Rows.Count > 0)
                {
                    foreach (Control MainMenuItem in this.Controls)
                    {
                        if (MainMenuItem is Button || MainMenuItem is Label)
                        {
                            for (int i = 0; i < dtField.Rows.Count; i++)
                            {
                                if (MainMenuItem.Tag.ToString() == (dtField.Rows[i]["MenuName"].ToString()))
                                {
                                    MainMenuItem.Enabled = true;
                                }
                            }
                        }
                    }
                }
               
                
                
                //if ((TimeSheetApprovalCount + LeaveReqApprovalCount + LoanReqApprovalCount + ResignationReqApprovalCount + OTReqApprovalCount + PermissionReqApprovalCount + SalaryProcessApprovalCount + PurchaseOrderApprvalCount + ProjectIntiApprvalCount) > 0)
                //{
                //    FrmApprovalListMain ApprovalListMain = new FrmApprovalListMain();
                //    ApprovalListMain.Show();
                //    ApprovalListMain.BringToFront();
                //}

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
           // TimeSheet.WindowState = FormWindowState.Minimized;
           // Payroll.WindowState = FormWindowState.Minimized;
            Purchase.WindowState = FormWindowState.Minimized;
          ///  Accounts.WindowState = FormWindowState.Minimized;
            Sales.WindowState = FormWindowState.Minimized;
           // Profile.WindowState = FormWindowState.Minimized;
            Stores.WindowState = FormWindowState.Minimized;
            Production.WindowState = FormWindowState.Minimized;
           // Quality.WindowState = FormWindowState.Minimized;
        }

        private void BtnTimeShhet_Click(object sender, EventArgs e)
        {
            try
            {
               // TimeSheet.WindowState = FormWindowState.Maximized;
               // TimeSheet.Show();
               // TimeSheet.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPayroll_Click(object sender, EventArgs e)
        {
            try
            {
                //Payroll.WindowState = FormWindowState.Maximized;
                //Payroll.Show();
                //Payroll.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPurchase_Click(object sender, EventArgs e)
        {
            try
            {
                Purchase.WindowState = FormWindowState.Maximized;
                Purchase.Show();
                Purchase.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAccounts_Click(object sender, EventArgs e)
        {
            try
            {
                //Accounts.WindowState = FormWindowState.Maximized;
                //Accounts.Show();
                //Accounts.BringToFront();
                ////con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select COUNT(*) From ViwPendingForm", con);
                //int a = Convert.ToInt32(cmd.ExecuteScalar());
                //con.Close();
                //if (a > 0)
                //{
                //    FrmPendingForm PendingForm = new FrmPendingForm();
                //    PendingForm.WindowState = FormWindowState.Normal;
                //    PendingForm.Show();
                //    PendingForm.BringToFront();
                //}
                //String Temp = "";
                //Temp = SW.SWGet_Name("SlNo", "Tbl_ReconciliationHd", "SlDate", SW.SWDateNow().ToString("dd/MMM/yyyy"));
                //if (Temp == "")
                //{
                //    FrmReconciliation Reconciliation = new FrmReconciliation();
                //    Reconciliation.WindowState = FormWindowState.Normal;
                //    Reconciliation.StartPosition = FormStartPosition.CenterScreen;
                //    Reconciliation.TopMost = true;
                //    Reconciliation.Show();
                //    Reconciliation.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSales_Click(object sender, EventArgs e)
        {
            try
            {
                Sales.WindowState = FormWindowState.Maximized;
                Sales.Show();
                Sales.BringToFront();
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select COUNT(*) From ViwPendingForm", con);
                //int a = Convert.ToInt32(cmd.ExecuteScalar());
                //con.Close();
                //if (a > 0)
                //{
                //    FrmPendingForm PendingForm = new FrmPendingForm();
                //    PendingForm.WindowState = FormWindowState.Normal;
                //    PendingForm.Show();
                //    PendingForm.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmHomeScreen_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (_altF4Pressed)
                {
                    if (e.CloseReason == CloseReason.UserClosing)
                        e.Cancel = true;
                    _altF4Pressed = false;
                }
                else
                {
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close(); 
                   // timer1.Stop();
                    Environment.Exit(0);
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

        private void toolStripBtnSignOut_Click(object sender, EventArgs e)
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

        private void FrmHomeScreen_FormClosed(object sender, FormClosedEventArgs e)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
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
            DataSet ApprovalDS = new DataSet();
            String EmployeeCode = "";
            String WeekNo;
            EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            DateTimeFormatInfo dfi = DateTimeFormatInfo.CurrentInfo;
            Calendar cal = dfi.Calendar;
            WeekNo = cal.GetWeekOfYear(SW.SWDateNow(), dfi.CalendarWeekRule, dfi.FirstDayOfWeek).ToString();
            ApprovalDS = BL.GetAllApprovalList(EmployeeCode, Convert.ToInt16(WeekNo) - 1);
            if (MdlAuto.ApprovalList != null)
            {
                if (MdlAuto.ApprovalList.Tables.Count > 0)
                {
                    MdlAuto.ApprovalList.Tables.Clear();
                }
            }
            MdlAuto.ApprovalList = ApprovalDS;
            DataTable TimeSheetDtData = new DataTable();
            DataTable LeaveReqDtData = new DataTable();
            DataTable LoanReqDtData = new DataTable();
            DataTable ResignationReqDtData = new DataTable();
            DataTable OTReqDtData = new DataTable();
            DataTable PermissionReqDtData = new DataTable();
            DataTable SalaryProcessDtData = new DataTable();
            DataTable PurchaseOrderDtData = new DataTable();
            DataTable ProjectIntirDtData = new DataTable();
            TimeSheetDtData = ApprovalDS.Tables[0];
            LeaveReqDtData = ApprovalDS.Tables[1];
            LoanReqDtData = ApprovalDS.Tables[2];
            ResignationReqDtData = ApprovalDS.Tables[3];
            OTReqDtData = ApprovalDS.Tables[4];
            PermissionReqDtData = ApprovalDS.Tables[5];
            SalaryProcessDtData = ApprovalDS.Tables[6];
            PurchaseOrderDtData = ApprovalDS.Tables[7];
            ProjectIntirDtData = ApprovalDS.Tables[8];
            DataView TimeSheetApprovaldv = new DataView(TimeSheetDtData, "PendingStatus = 'Pending'", "PendingStatus", DataViewRowState.CurrentRows);
            DataView LeaveApprovaldv = new DataView(LeaveReqDtData, "PendingStatus = 'Pending'", "LeaveRequestNo", DataViewRowState.CurrentRows);
            DataView LoanApprovaldv = new DataView(LoanReqDtData, "PendingStatus = 'Pending'", "LoanRequestNo", DataViewRowState.CurrentRows);
            DataView ResignationApprovaldv = new DataView(ResignationReqDtData, "PendingStatus = 'Pending'", "ResignationNo", DataViewRowState.CurrentRows);
            DataView OTApprovaldv = new DataView(OTReqDtData, "PendingStatus = 'Pending'", "OTFormNo", DataViewRowState.CurrentRows);
            DataView PermissionApprovaldv = new DataView(PermissionReqDtData, "PendingStatus = 'Pending'", "RequestNo", DataViewRowState.CurrentRows);
            DataView SalaryProcessdv = new DataView(SalaryProcessDtData, "PendingStatus = 'Pending'", "PMonth", DataViewRowState.CurrentRows);
            DataView PurchaseOrderdv = new DataView(PurchaseOrderDtData, "PendingStatus = 'Pending'", "PurchaseOrderNo", DataViewRowState.CurrentRows);
            DataView ProjectIntirdv = new DataView(ProjectIntirDtData, "PendingStatus = 'Pending'", "PINNo", DataViewRowState.CurrentRows);
            TimeSheetApprovalCount = TimeSheetApprovaldv.Count;
            LeaveReqApprovalCount = LeaveApprovaldv.Count;
            LoanReqApprovalCount = LoanApprovaldv.Count;
            ResignationReqApprovalCount = ResignationApprovaldv.Count;
            OTReqApprovalCount = OTApprovaldv.Count;
            PermissionReqApprovalCount = PermissionApprovaldv.Count;
            SalaryProcessApprovalCount = SalaryProcessdv.Count;
            PurchaseOrderApprvalCount = PurchaseOrderdv.Count;
            ProjectIntiApprvalCount = ProjectIntirdv.Count;
            //LnkLblApprovals.Text = "Approvals(" + (TimeSheetApprovalCount + LeaveReqApprovalCount + LoanReqApprovalCount + ResignationReqApprovalCount + OTReqApprovalCount + PermissionReqApprovalCount + SalaryProcessApprovalCount + PurchaseOrderApprvalCount + ProjectIntiApprvalCount) + ")";
            MdlAuto.StrApprovalCount = TimeSheetApprovalCount + LeaveReqApprovalCount + LoanReqApprovalCount + ResignationReqApprovalCount + OTReqApprovalCount + PermissionReqApprovalCount + SalaryProcessApprovalCount + PurchaseOrderApprvalCount + ProjectIntiApprvalCount;
            LnkLblApprovals.Text = "Approvals(" + MdlAuto.StrApprovalCount + ")";
        }

        private void RequestStstus()
        {
            DataSet RequestDS = new DataSet();
            String EmployeeCode = "";
            EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            RequestDS = BL.GetAllApprovalStatus(EmployeeCode);
            if (MdlAuto.StatusList != null)
            {
                if (MdlAuto.StatusList.Tables.Count > 0)
                {
                    MdlAuto.StatusList.Tables.Clear();
                }
            }
            MdlAuto.StatusList = RequestDS;
            DataTable ReqDtData = new DataTable();
            ReqDtData = RequestDS.Tables[0];
            DataView ReqDtDatadv = new DataView(ReqDtData, "", "RequestNo", DataViewRowState.CurrentRows);
            StatusCount = ReqDtDatadv.Count;
            //LnkLblStatus.Text = "Status(" + (StatusCount) + ")";
            MdlAuto.StrStatusCount = StatusCount;
            LnkLblStatus.Text = "Status(" + (MdlAuto.StrStatusCount) + ")";
        }

        private void LnkLblApprovals_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                if ((TimeSheetApprovalCount + LeaveReqApprovalCount + LoanReqApprovalCount + ResignationReqApprovalCount + OTReqApprovalCount + PermissionReqApprovalCount + SalaryProcessApprovalCount + PurchaseOrderApprvalCount + ProjectIntiApprvalCount) > 0)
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

        private void LnkLblPending_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                //if (TimeSheetPendingCount > 0)
                //{
                //    FrmTimeSheetApproval TimeSheetApproval = new FrmTimeSheetApproval();
                //    TimeSheetApproval.WindowState = FormWindowState.Normal;
                //    TimeSheetApproval.Show();
                //    TimeSheetApproval.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPersonalProfile_Click(object sender, EventArgs e)
        {
            try
            {
                Personal.WindowState = FormWindowState.Maximized;
                Personal.Show();
                Personal.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmHomeScreen_Activated(object sender, EventArgs e)
        {
            try
            {
                //SWOTCommon SW = new SWOTCommon();
                //SqlConnection vmCon = SW.SwotConnection();
                //string _sql = "select count(*) Counts from ViwApproverList where EmployeeCode='" + MdlAuto.StrUserName + "'";
                //SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
                //vmCon.Open();
                //int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
                //vmCon.Close();
                //if (System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable())
                //{
                //    if (_Counts > 0)
                //    {
                ////ApprovalList();
                //////    }
                //////}
                ////RequestStstus();
                ////LnkLblApprovals.Text = "Approvals(" + MdlAuto.StrApprovalCount + ")";
                ////LnkLblStatus.Text = "Status(" + (MdlAuto.StrStatusCount) + ")";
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
                if (StatusCount > 0)
                {
                //    FrmApprovalStatus ApprovalStatus = new FrmApprovalStatus();
                //    ApprovalStatus.Show();
                //    ApprovalStatus.BringToFront();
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

        private bool _altF4Pressed = false;

        private void FrmHomeScreen_KeyDown(object sender, KeyEventArgs e)
        {
            _altF4Pressed = false;
            if (e.Alt && e.KeyCode == Keys.F4)
                _altF4Pressed = true;
        }

        private void LblTimeSheets_Click(object sender, EventArgs e)
        {
            try
            {
              //  TimeSheet.WindowState = FormWindowState.Maximized;
               // TimeSheet.Show();
               // TimeSheet.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblPayroll_Click(object sender, EventArgs e)
        {
            try
            {
                //Payroll.WindowState = FormWindowState.Maximized;
                //Payroll.Show();
                //Payroll.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblPurchase_Click(object sender, EventArgs e)
        {
            try
            {
                Purchase.WindowState = FormWindowState.Maximized;
                Purchase.Show();
                Purchase.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblAccounts_Click(object sender, EventArgs e)
        {
            try
            {
                //Accounts.WindowState = FormWindowState.Maximized;
                //Accounts.Show();
                //Accounts.BringToFront();
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select COUNT(*) From ViwPendingForm", con);
                //int a = Convert.ToInt32(cmd.ExecuteScalar());
                //con.Close();
                //if (a > 0)
                //{
                //    //FrmPendingForm PendingForm = new FrmPendingForm();
                //    //PendingForm.WindowState = FormWindowState.Normal;
                //    //PendingForm.Show();
                //    //PendingForm.BringToFront();
                //}
                //String Temp = "";
                //Temp = SW.SWGet_Name("SlNo", "Tbl_ReconciliationHd", "SlDate", SW.SWDateNow().ToString("dd/MMM/yyyy"));
                //if (Temp == "")
                //{
                //    FrmReconciliation Reconciliation = new FrmReconciliation();
                //    Reconciliation.WindowState = FormWindowState.Normal;
                //    Reconciliation.StartPosition = FormStartPosition.CenterScreen;
                //    Reconciliation.TopMost = true;
                //    Reconciliation.Show();
                //    Reconciliation.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblSales_Click(object sender, EventArgs e)
        {
            try
            {
                Sales.WindowState = FormWindowState.Maximized;
                Sales.Show();
                Sales.BringToFront();
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select COUNT(*) From ViwPendingForm", con);
                //int a = Convert.ToInt32(cmd.ExecuteScalar());
                //con.Close();
                //if (a > 0)
                //{
                //    FrmPendingForm PendingForm = new FrmPendingForm();
                //    PendingForm.WindowState = FormWindowState.Normal;
                //    PendingForm.Show();
                //    PendingForm.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblPersonalProfile_Click(object sender, EventArgs e)
        {
            try
            {
               // Profile.WindowState = FormWindowState.Maximized;
               // Profile.Show();
               // Profile.BringToFront();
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
                if (StatusCount > 0)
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
                if ((TimeSheetApprovalCount + LeaveReqApprovalCount + LoanReqApprovalCount + ResignationReqApprovalCount + OTReqApprovalCount + PermissionReqApprovalCount + SalaryProcessApprovalCount + PurchaseOrderApprvalCount + ProjectIntiApprvalCount) > 0)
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

        private void BtnPending_Click(object sender, EventArgs e)
        {
            try
            {
                //if (TimeSheetPendingCount > 0)
                //{
                //    FrmTimeSheetApproval TimeSheetApproval = new FrmTimeSheetApproval();
                //    TimeSheetApproval.WindowState = FormWindowState.Normal;
                //    TimeSheetApproval.Show();
                //    TimeSheetApproval.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            try
            {
                toolStripLblTIme.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MMM/yyyy HH:mm:ss");
                int Mins = SW.SWDateNow().Minute;
                if (Mins % 5 == 0)
                {
                    if (System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable())
                    {
                        //ApprovalList();
                        //RequestStstus();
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

        private void BtnStores_Click(object sender, EventArgs e)
        {
            try
            {
                Stores.WindowState = FormWindowState.Maximized;
                Stores.Show();
                Stores.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblStores_Click(object sender, EventArgs e)
        {
            try
            {
                Stores.WindowState = FormWindowState.Maximized;
                Stores.Show();
                Stores.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnQuality_Click(object sender, EventArgs e)
        {
            try
            {
                //Quality.WindowState = FormWindowState.Maximized;
                //Quality.Show();
                //Quality.BringToFront();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProduction_Click(object sender, EventArgs e)
        {
            try
            {
                Production.WindowState = FormWindowState.Maximized;
                Production.Show();
                Production.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
