using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmCreateAccount : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        String StrAction, StrErrorResult, StrUserPassword;
        String StrUpdate, StrDelete;
        int Count = 0;
        int Count1 = 0;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        DataTable MainMenuDtData = new DataTable();
        DataTable TimeSheetDtData = new DataTable();
        DataTable PayrollDtData = new DataTable();
        DataTable PurchaseDtData = new DataTable();
        DataTable AccountsDtData = new DataTable();
        DataTable SalesDtData = new DataTable();
        DataTable ProfileDtData = new DataTable();

        DataRow MainMenuDRow;
        DataRow TimeSheetDRow;
        DataRow PayrollDRow;
        DataRow PurchaseDRow;
        DataRow AccountsDRow;
        DataRow SalesDRow;
        DataRow ProfileDRow;

        public FrmCreateAccount()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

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
            base.WndProc(ref m);
        }

        private void FrmCreateAccount_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdCreateAccount);
                SW.SWRowHeaderNo(GrdCreateAccount);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtEmployeeName.Focus();
                this.Width = 617;

                MainMenuDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("Password", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("DepartmentCode", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("UserId", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("Status", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                MainMenuDtData.Columns.Add(new DataColumn("ICount", typeof(int)));

                TimeSheetDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                TimeSheetDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                TimeSheetDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                TimeSheetDtData.Columns.Add(new DataColumn("Parent", typeof(String)));
                TimeSheetDtData.Columns.Add(new DataColumn("Count", typeof(int)));
                TimeSheetDtData.Columns.Add(new DataColumn("IUpdate", typeof(int)));
                TimeSheetDtData.Columns.Add(new DataColumn("IDelete", typeof(int)));

                PayrollDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                PayrollDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                PayrollDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                PayrollDtData.Columns.Add(new DataColumn("Parent", typeof(String)));
                PayrollDtData.Columns.Add(new DataColumn("Count", typeof(int)));
                PayrollDtData.Columns.Add(new DataColumn("IUpdate", typeof(int)));
                PayrollDtData.Columns.Add(new DataColumn("IDelete", typeof(int)));

                PurchaseDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                PurchaseDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                PurchaseDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                PurchaseDtData.Columns.Add(new DataColumn("Parent", typeof(String)));
                PurchaseDtData.Columns.Add(new DataColumn("Count", typeof(int)));
                PurchaseDtData.Columns.Add(new DataColumn("IUpdate", typeof(int)));
                PurchaseDtData.Columns.Add(new DataColumn("IDelete", typeof(int)));

                AccountsDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                AccountsDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                AccountsDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                AccountsDtData.Columns.Add(new DataColumn("Parent", typeof(String)));
                AccountsDtData.Columns.Add(new DataColumn("Count", typeof(int)));
                AccountsDtData.Columns.Add(new DataColumn("IUpdate", typeof(int)));
                AccountsDtData.Columns.Add(new DataColumn("IDelete", typeof(int)));

                SalesDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                SalesDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                SalesDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                SalesDtData.Columns.Add(new DataColumn("Parent", typeof(String)));
                SalesDtData.Columns.Add(new DataColumn("Count", typeof(int)));
                SalesDtData.Columns.Add(new DataColumn("IUpdate", typeof(int)));
                SalesDtData.Columns.Add(new DataColumn("IDelete", typeof(int)));

                ProfileDtData.Columns.Add(new DataColumn("UserType", typeof(String)));
                ProfileDtData.Columns.Add(new DataColumn("UserName", typeof(String)));
                ProfileDtData.Columns.Add(new DataColumn("MenuName", typeof(String)));
                ProfileDtData.Columns.Add(new DataColumn("Parent", typeof(String)));
                ProfileDtData.Columns.Add(new DataColumn("Count", typeof(int)));
                ProfileDtData.Columns.Add(new DataColumn("IUpdate", typeof(int)));
                ProfileDtData.Columns.Add(new DataColumn("IDelete", typeof(int)));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCreateAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCreateAccount_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            String StrSql = "", Where = "Where";
            switch (_strOpt)
            {
                case "EmployeeMaster":
                    if (TbCtrlCreateAccount.SelectedTab.Text == "Add")
                    {
                        SW.SWComSearch("Select distinct EmployeeCode,EmployeeName From ViwEmployeeAccountPnd Where DepartmentCode='" + TxtDepartmentCode.Text + "'", "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        if (CmbSUserType.Text != "")
                        {
                            StrSql = "Select Distinct A.EmployeeCode,B.EmployeeName From Tbl_LoginDetails A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.UserType='" + CmbSUserType.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct A.EmployeeCode,B.EmployeeName From Tbl_LoginDetails A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode";
                        }
                        SW.SWComSearch(StrSql, "EmployeeMaster", "A.EmployeeCode", "EmployeeName", this, "" + Where + "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EmployeeMaster":
                    if (TbCtrlCreateAccount.SelectedTab.Text == "Add")
                    {
                        TxtEmployeeCode.Text = FrmView.listvar;
                        TxtEmployeeName.Text = FrmView.ListSubVar;
                    }
                    else
                    {
                        TxtSEmployeeCode.Text = FrmView.listvar;
                        TxtSEmployeeName.Text = FrmView.ListSubVar;
                    }
                    break;
            }
        }

        public void DisplayMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                MainMenuDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayTimeSheetMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                TimeSheetDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPayrollMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                PayrollDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPurchaseMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                PurchaseDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayAccountsMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                AccountsDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySalesMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                SalesDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayProfileMainTree(String UserType, String UserName, String Type)
        {
            try
            {
                ProfileDtData = BL.SelectUserAccount(UserType, UserName, Type);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertUserAccount(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertUserAccount(StrFlagtype);
            }
        }

        private void InsertUserAccount(String Type)
        {
            //////*****  Main Menu  ******//////////
            for (int i = 0; i < MainMenuDtData.Rows.Count; i++)
            {
                if (MainMenuDtData.Rows[i]["MenuName"].ToString() != "")
                {
                    foreach (TreeNode node in MainTree.Nodes)
                    {
                        Count1 = 0;
                        if (node.Text == MainMenuDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(MainMenuDtData.Rows[i]["ICount"]) == Count1)
                        {
                            node.Checked = true;
                        }
                        else
                        {
                            Count1++;
                            NodeExistsChecked1(node, MainMenuDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(MainMenuDtData.Rows[i]["ICount"]));
                        }
                    }
                }
            }
            MainMenuDtData.Rows.Clear();

            foreach (TreeNode node in MainTree.Nodes)
            {
                Count = 0;
                if (node.Checked == true)
                {
            MainMenuDRow = MainMenuDtData.NewRow();
                    if (StrAction == "Save")
                    {
                        MainMenuDRow["UserType"] = CmbUserType.Text;
                        MainMenuDRow["UserName"] = TxtUserName.Text;
                        MainMenuDRow["Password"] = BR.EncryptData("SWOTMAYA",TxtPassword.Text);
                        MainMenuDRow["DepartmentCode"] = TxtDepartmentCode.Text;
                        MainMenuDRow["EmployeeCode"] = TxtEmployeeCode.Text;
                    }
                    else
                    {
                        MainMenuDRow["UserType"] = CmbUserType.Text;
                        MainMenuDRow["UserName"] = TxtUserName.Text;
                        if (TxtNewPassword.Text != "" && TxtNewPassword.Text != null)
                        {
                            MainMenuDRow["Password"] = BR.EncryptData("SWOTMAYA",TxtPassword.Text);
                        }
                        else
                        {
                            String Password = "";
                            Password = BR.DecryptData("SWOTMAYA",SW.SWGetTblFld("Password", "Tbl_LoginDetails", "UserType", CmbUserType.Text, "UserName", TxtUserName.Text, "", ""));
                            MainMenuDRow["Password"] = BR.EncryptData("SWOTMAYA",Password);
                        }
                        MainMenuDRow["DepartmentCode"] = TxtDepartmentCode.Text;
                        MainMenuDRow["EmployeeCode"] = TxtEmployeeCode.Text;
                    }
                    MainMenuDRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    MainMenuDRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    String ChkStatus;
                    if (ChkInActive.Checked == true)
                    {
                        ChkStatus = "InActive";
                    }
                    else
                    {
                        ChkStatus = "Active";
                    }
                    MainMenuDRow["Status"] = ChkStatus;
                    MainMenuDRow["MenuName"] = node.Text;
                    MainMenuDRow["ICount"] = Count;
                    MainMenuDtData.Rows.Add(MainMenuDRow);
                    Count++;
                    NodeExistsCheckedSubNodeMain(node, MainMenuDtData, MainMenuDRow);
                }
                else
                {
                    Count++;
                    NodeExistsCheckedSubNodeMain(node, MainMenuDtData, MainMenuDRow);
                }
            }

            DataTable dt = new DataTable();

            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            DataTable DtAllocate4 = new DataTable();
            DataTable DtAllocate5 = new DataTable();
            DataTable DtAllocate6 = new DataTable();

            DtAllocate = MainMenuDtData;
            DtAllocate1 = TimeSheetDtData;
            DtAllocate2 = PayrollDtData;
            DtAllocate3 = PurchaseDtData;
            DtAllocate4 = AccountsDtData;
            DtAllocate5 = SalesDtData;
            DtAllocate6 = ProfileDtData;

            dt = BL.UserAccount(CmbUserType.Text, TxtUserName.Text, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3,
                DtAllocate4, DtAllocate5, DtAllocate6, Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                if (TxtNewPassword.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Update Tbl_LoginDetails Set Password='" + BR.EncryptData("SWOTMAYA", TxtNewPassword.Text) + "' Where UserName='" + TxtUserName.Text + "'", con);
                    TheReader = cmd.ExecuteReader(); 
                    TheReader.Close();
                    con.Close();
                }
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                foreach (TreeNode node in MainTree.Nodes)
                {
                    node.Checked = false;
                    if (node.Nodes.Count > 0)
                    {
                        NotChecked(node);
                    }
                }
                SubTree.Nodes.Clear();
                this.Width = 617;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                LblOldPassword.Visible = false;
                LblNewPassword.Visible = false;
                LblConfirmNewPassword.Visible = false;
                TxtOldPassword.Visible = false;
                TxtNewPassword.Visible = false;
                TxtConfirmNewPassword.Visible = false;
                LblPassword.Visible = true;
                LblConfirmPassword.Visible = true;
                TxtPassword.Visible = true;
                TxtConfirmPassword.Visible = true;
                LblS5.Visible = true;
                LblS6.Visible = true;
                CmbDepartment.Text = "";
                CmbUserType.Enabled = true;
                CmbDepartment.Enabled = true;
                CmbUserType.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    TxtPassword.Tag = "S Password";
                    TxtConfirmPassword.Tag = "S Confirm Password";
                    TxtOldPassword.Tag = "";
                    TxtNewPassword.Tag = "";
                    TxtConfirmNewPassword.Tag = "";
                }
                else
                {
                    StrAction = "Update";
                    TxtPassword.Tag = "";
                    TxtConfirmPassword.Tag = "";
                    if (TxtNewPassword.Text != "")
                    {
                        TxtConfirmNewPassword.Tag = "S Confirm New Password";
                    }
                    else
                    {
                        TxtConfirmNewPassword.Tag = "";
                    }
                }
                if (TxtEmployeeCode.Text == "")
                {
                    MessageBox.Show("Employee Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEmployeeCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    foreach (TreeNode node in MainTree.Nodes)
                    {
                        node.Checked = false;
                        if (node.Nodes.Count > 0)
                        {
                            NotChecked(node);
                        }
                    }
                    SubTree.Nodes.Clear();
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CmbUserType.Enabled = true;
                    CmbDepartment.Enabled = true;
                    LblOldPassword.Visible = false;
                    LblNewPassword.Visible = false;
                    LblConfirmNewPassword.Visible = false;
                    TxtOldPassword.Visible = false;
                    TxtNewPassword.Visible = false;
                    TxtConfirmNewPassword.Visible = false;
                    LblPassword.Visible = true;
                    LblConfirmPassword.Visible = true;
                    TxtPassword.Visible = true;
                    TxtConfirmPassword.Visible = true;
                    LblS5.Visible = true;
                    LblS6.Visible = true;
                    CmbDepartment.Text = "";
                    CmbUserType.SelectedIndex = -1;
                    CmbDepartment.Focus();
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

        private void CmbDepartment_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrDepartmentName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbDepartment.Items.Clear();
                cmd = new SqlCommand("select distinct DepartmentName from Tbl_DepartmentMaster", con);
                TheReader = cmd.ExecuteReader();
                CmbDepartment.Items.Clear();
                while (TheReader.Read())
                {
                    StrDepartmentName = TheReader["DepartmentName"].ToString();

                    if (StrDepartmentName != "" && StrDepartmentName != null)
                    {
                        CmbDepartment.Items.Add(StrDepartmentName);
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void CmbDepartment_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbDepartment.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        TxtDepartmentCode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbDepartment.Text);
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

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (CmbUserType.Text != "Guest")
                    {
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UserAccount");
                        FrmV.ShowDialog(this);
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

        private void TxtEmployeeName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (CmbUserType.Text != "Guest")
                    {
                        SW.VisibleF1Hlp(LblS3, LblHelp, 0);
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

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbUserType.Text != "Guest")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UserAccount");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbUserType.Text != "Guest")
                    {
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UserAccount");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUserName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    System.Text.RegularExpressions.Regex _OldPassword = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtUserName.Text.Length > 0)
                    {
                        if (_OldPassword.IsMatch(TxtUserName.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtUserName.Clear();
                            TxtUserName.Focus();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    e.Handled = true;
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

        private void TxtUserName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtUserName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_LoginDetails", "UserName", TxtUserName.Text) == false)
                        {
                            TxtUserName.Text = "";
                            TxtUserName.Focus();
                        }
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

        private void TxtPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtUserName.Text != "")
                {
                    System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtPassword.Text.Length > 0)
                    {
                        if (_Password.IsMatch(TxtPassword.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtPassword.Clear();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Enter User Name", CompanyName);
                    e.Handled = true;
                    TxtUserName.Focus();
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

        private void TxtConfirmPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtConfirmPassword.Text != "")
                {
                    if (TxtPassword.Text != "")
                    {
                        String PassWord = "", ConfirmPassword = "";
                        PassWord = TxtPassword.Text;
                        ConfirmPassword = TxtConfirmPassword.Text;
                        if (PassWord == ConfirmPassword)
                        {
                        }
                        else
                        {
                            MessageBox.Show("Confirm Password Mismatch", SW.strCompanyName);
                            TxtConfirmPassword.Clear();
                            TxtConfirmPassword.Focus();
                        }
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

        private void TxtConfirmPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtPassword.Text != "")
                {
                    System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtConfirmPassword.Text.Length > 0)
                    {
                        if (_Password.IsMatch(TxtConfirmPassword.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtConfirmPassword.Clear();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Enter Password", CompanyName);
                    e.Handled = true;
                    TxtPassword.Focus();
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

        private void TxtOldPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                if (TxtOldPassword.Text.Length > 0)
                {
                    if (_Password.IsMatch( TxtOldPassword.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                        TxtOldPassword.Clear();
                        e.Handled = true;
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

        private void TxtOldPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                String StrDBPassword = "";
                con.Open();
                String StrSql = "Select Password From Tbl_LoginDetails Where UserName='" + TxtUserName.Text + "'";
                cmd = new SqlCommand(StrSql, con);
                TheReader = cmd.ExecuteReader();
                if (TheReader.Read())
                {
                    if (TheReader["Password"] == DBNull.Value)
                    {
                        StrDBPassword = "";
                    }
                    else
                    {
                        StrDBPassword = BR.DecryptData("SWOTMAYA",TheReader["Password"].ToString());
                    }
                }
                String OldPassword = "";
                if (TxtOldPassword.Text != "")
                {
                    OldPassword = TxtOldPassword.Text;
                    if (StrDBPassword == OldPassword)
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invalid Password", SW.strCompanyName);
                        TxtOldPassword.Clear();
                        TxtOldPassword.Focus();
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void TxtNewPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtOldPassword.Text != "")
                {
                    System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtNewPassword.Text.Length > 0)
                    {
                        if (_Password.IsMatch(TxtNewPassword.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtNewPassword.Clear();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Old Password should not be empty", SW.strCompanyName);
                    e.Handled = true;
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

        private void TxtNewPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtNewPassword.Text != "")
                {
                    String NewPassWord = "", OldPassword = "";
                    OldPassword = TxtOldPassword.Text;
                    NewPassWord = TxtNewPassword.Text;
                    if (NewPassWord != OldPassword)
                    {
                    }
                    else
                    {
                        MessageBox.Show("Password Already Exist", SW.strCompanyName);
                        TxtNewPassword.Clear();
                        TxtNewPassword.Focus();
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

        private void TxtConfirmNewPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtNewPassword.Text != "")
                {
                    System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtConfirmNewPassword.Text.Length > 0)
                    {
                        if (_Password.IsMatch(TxtConfirmNewPassword.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtConfirmNewPassword.Clear();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Enter New Password", CompanyName);
                    e.Handled = true;
                    TxtNewPassword.Focus();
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

        private void TxtConfirmNewPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                String NewPassWord = "", NewConfirmPassword = "";
                NewPassWord = TxtNewPassword.Text;
                NewConfirmPassword = TxtConfirmNewPassword.Text;
                if (NewPassWord != "" && NewConfirmPassword != "")
                {
                    if (NewPassWord == NewConfirmPassword)
                    {
                    }
                    else
                    {
                        MessageBox.Show("New Confirm Password Mismatch", SW.strCompanyName);
                        TxtConfirmNewPassword.Clear();
                        TxtConfirmNewPassword.Focus();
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

        private void CmbSUserType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSUserType.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    if (TxtSEmployeeCode.Text != "")
                    {
                        StrSql = "Select Distinct UserType,DepartmentCode,EmployeeCode,UserName From Tbl_LoginDetails Where UserType='" + CmbSUserType.Text + "' and EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                    }
                    else
                    {
                        StrSql = "Select Distinct UserType,DepartmentCode,EmployeeCode,UserName From Tbl_LoginDetails Where UserType='" + CmbSUserType.Text + "'";
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    GrdCreateAccount.Rows.Clear();
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdCreateAccount.Rows.Add();
                            GrdCreateAccount.Rows[row].Cells[0].Value = TheReader["UserType"].ToString();
                            if (TheReader["UserType"].ToString() != "Guest")
                            {
                                GrdCreateAccount.Rows[row].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["EmployeeCode"].ToString());
                            }
                            else
                            {
                                GrdCreateAccount.Rows[row].Cells[2].Value = TheReader["EmployeeCode"].ToString().Substring(0, 1) + "uest" + TheReader["EmployeeCode"].ToString().Substring(1, 1);
                            }
                            GrdCreateAccount.Rows[row].Cells[1].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                            GrdCreateAccount.Rows[row].Cells[5].Value = TheReader["UserName"].ToString();
                            row += 1;
                        }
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void TxtSEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSUserType.Text != "Guest")
                {
                    Callsearch("EmployeeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UserAccount");
                    FrmV.ShowDialog(this);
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

        private void TxtSEmployeeName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (CmbSUserType.Text != "Guest")
                {
                    SW.VisibleF1Hlp(TxtSEmployeeName, LblSHelp, 0);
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

        private void TxtSEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbSUserType.Text != "Guest")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UserAccount");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbSUserType.Text != "Guest")
                    {
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UserAccount");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSUserType.Text != "Guest")
                {
                    if (TxtSEmployeeName.Text != "")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        String StrSql = "";
                        if (CmbSUserType.Text != "")
                        {
                            StrSql = "Select Distinct UserType,DepartmentCode,EmployeeCode,UserName From Tbl_LoginDetails Where EmployeeCode='" + TxtSEmployeeCode.Text + "' and UserType='" + CmbSUserType.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct UserType,DepartmentCode,EmployeeCode,UserName From Tbl_LoginDetails Where EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        }
                        cmd = new SqlCommand(StrSql, con);
                        TheReader = cmd.ExecuteReader();
                        int row = 0;
                        if (TheReader.HasRows)
                        {
                            GrdCreateAccount.Rows.Clear();
                            while (TheReader.Read())
                            {
                                GrdCreateAccount.Rows.Add();
                                GrdCreateAccount.Rows[row].Cells[0].Value = TheReader["UserType"].ToString();
                                if (TheReader["UserType"].ToString() != "Guest")
                                {
                                    GrdCreateAccount.Rows[row].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["EmployeeCode"].ToString());
                                }
                                else
                                {
                                    GrdCreateAccount.Rows[row].Cells[2].Value = TheReader["EmployeeCode"].ToString().Substring(0, 1) + "uest" + TheReader["EmployeeCode"].ToString().Substring(1, 1);
                                }
                                GrdCreateAccount.Rows[row].Cells[1].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                                GrdCreateAccount.Rows[row].Cells[5].Value = TheReader["UserName"].ToString();
                                row += 1;
                            }
                        }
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void GrdCreateAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdCreateAccount.CurrentCell.ColumnIndex == 3)
                    {
                        FrmCreateAccount_Activated("", e);
                        String StrDepartmentName = "";
                        SW.SWFormButtonStatus(this, "Update");
                        CmbUserType.Enabled = false;
                        CmbDepartment.Enabled = false;
                        con = SW.SwotConnection();
                        con.Open();
                        CmbDepartment.Items.Clear();
                        cmd = new SqlCommand("select distinct DepartmentName from Tbl_DepartmentMaster", con);
                        TheReader = cmd.ExecuteReader();
                        CmbDepartment.Items.Clear();
                        while (TheReader.Read())
                        {
                            StrDepartmentName = TheReader["DepartmentName"].ToString();

                            if (StrDepartmentName != "" && StrDepartmentName != null)
                            {
                                CmbDepartment.Items.Add(StrDepartmentName);
                            }
                        }
                        con.Close();
                        StrAction = "Update";
                        DisplayHeaderTable(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "Select");
                        ////DisplayTimeSheetMainTree(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "SelectTimeSheet");
                        ////DisplayPayrollMainTree(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "SelectPayroll");
                        ////DisplayPurchaseMainTree(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "SelectPurchase");
                        ////DisplayAccountsMainTree(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "SelectAccounts");
                        ////DisplaySalesMainTree(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "SelectSales");
                        ////DisplayProfileMainTree(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "SelectProfile");
                        BtnSubmit.Enabled = true;
                        TbCtrlCreateAccount.SelectedTab = Add;
                    }
                    else if (GrdCreateAccount.CurrentCell.ColumnIndex == 4)
                    {
                        FrmCreateAccount_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectUserAccount(Convert.ToString(GrdCreateAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdCreateAccount.CurrentRow.Cells[5].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void GrdCreateAccount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCreateAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCreateAccount_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCreateAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String UserType, String UserName, String Type)
        {
            MainMenuDtData = BL.SelectUserAccount(UserType, UserName, Type);
            if (MainMenuDtData.Rows.Count > 0)
            {
                for (int i = 0; i < MainMenuDtData.Rows.Count; i++)
                {
                    TxtEmployeeCode.Text = MainMenuDtData.Rows[i]["EmployeeCode"].ToString();

                    if (UserType != "Guest")
                    {
                        TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", MainMenuDtData.Rows[i]["EmployeeCode"].ToString());
                    }
                    else
                    {
                        TxtEmployeeName.Text = MainMenuDtData.Rows[i]["EmployeeCode"].ToString().Substring(0, 1) + "uest" + MainMenuDtData.Rows[i]["EmployeeCode"].ToString().Substring(1, 1);
                    }
                    TxtDepartmentCode.Text = MainMenuDtData.Rows[i]["DepartmentCode"].ToString();
                    String Department = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", MainMenuDtData.Rows[i]["DepartmentCode"].ToString());
                    CmbDepartment.Text = Department;
                    CmbUserType.Text = MainMenuDtData.Rows[i]["UserType"].ToString();
                    TxtUserName.Text = MainMenuDtData.Rows[i]["Username"].ToString();
                    StrUserPassword = BR.DecryptData("SWOTMAYA", MainMenuDtData.Rows[i]["Password"].ToString());
                    if (MainMenuDtData.Rows[i]["Status"].ToString() == "Active")
                    {
                        ChkInActive.Checked = false;
                    }
                    else
                    {
                        ChkInActive.Checked = true;
                    }
                }
            }
            LblPassword.Visible = false;
            LblConfirmPassword.Visible = false;
            TxtPassword.Visible = false;
            TxtConfirmPassword.Visible = false;
            LblS5.Visible = false;
            LblS6.Visible = false;
            LblOldPassword.Visible = true;
            LblNewPassword.Visible = true;
            LblConfirmNewPassword.Visible = true;
            TxtOldPassword.Visible = true;
            TxtNewPassword.Visible = true;
            TxtConfirmNewPassword.Visible = true;
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                CmbSUserType.SelectedIndex = -1;
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
                CmbSUserType.Focus();
            }
        }

        private void FillGrid()
        {
            GrdCreateAccount.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select Distinct UserType,DepartmentCode,EmployeeCode,UserName From Tbl_LoginDetails", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdCreateAccount.Rows.Add();
                    GrdCreateAccount.Rows[row].Cells[0].Value = TheReader["UserType"].ToString();
                    if (TheReader["UserType"].ToString() != "Guest")
                    {
                        GrdCreateAccount.Rows[row].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["EmployeeCode"].ToString());
                    }
                    else
                    {
                        GrdCreateAccount.Rows[row].Cells[2].Value = TheReader["EmployeeCode"].ToString().Substring(0, 1) + "uest" + TheReader["EmployeeCode"].ToString().Substring(1, 1);
                    }
                    GrdCreateAccount.Rows[row].Cells[1].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                    GrdCreateAccount.Rows[row].Cells[5].Value = TheReader["UserName"].ToString();
                    row += 1;
                }
            }
        }

        private void NotChecked(TreeNode Tree)
        {
            foreach (TreeNode node in Tree.Nodes)
            {
                node.Checked = false;
                if (node.Nodes.Count > 0)
                {
                    NotChecked(node);
                }
            }
        }

        private void TbCtrlCreateAccount_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlCreateAccount.SelectedTab.Text == "Edit")
                {
                    this.Width = 617;
                    //foreach (TreeNode node in MainTree.Nodes)
                    //{
                    //    node.Checked = false;
                    //    if (node.Nodes.Count > 0)
                    //    {
                    //        NotChecked(node);
                    //    }
                    //}
                    //SubTree.Nodes.Clear();
                    ChkUpdate.Checked = false;
                    ChkDelete.Checked = false;
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                    //SW.SWCntrlsClear(this);
                    //FillGrid();
                    //CmbSUserType.Focus();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        LblOldPassword.Visible = false;
                        LblNewPassword.Visible = false;
                        LblConfirmNewPassword.Visible = false;
                        TxtOldPassword.Visible = false;
                        TxtNewPassword.Visible = false;
                        TxtConfirmNewPassword.Visible = false;
                        LblPassword.Visible = true;
                        LblConfirmPassword.Visible = true;
                        TxtPassword.Visible = true;
                        TxtConfirmPassword.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                        CmbUserType.Enabled = true;
                        CmbDepartment.Enabled = true;
                        CmbDepartment.Text = "";
                        CmbDepartment.Focus();
                        TxtEmployeeName.Focus();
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
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void BtnAuthentication_Click(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    TxtPassword.Tag = "S Password";
                    TxtConfirmPassword.Tag = "S Confirm Password";
                }
                else
                {
                    TxtPassword.Tag = "";
                    TxtConfirmPassword.Tag = "";
                    if (TxtNewPassword.Text != "")
                    {
                        TxtConfirmNewPassword.Tag = "S Confirm New Password";
                    }
                    else
                    {
                        TxtConfirmNewPassword.Tag = "";
                    }
                }
                if (SW.ValidateForm(this))
                {
                    this.Width = 1000;
                    SubTree.Nodes.Clear();
                    DataTable MainDt = new DataTable();
                    
                    for (int i = 0; i < MainMenuDtData.Rows.Count; i++)
                    {
                        if (MainMenuDtData.Rows[i]["MenuName"].ToString() != "")
                        {
                            foreach (TreeNode node in MainTree.Nodes)
                            {
                                Count1 = 0;
                                if (node.Text == MainMenuDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(MainMenuDtData.Rows[i]["ICount"]) == Count1)
                                {
                                    node.Checked = true;
                                }
                                else
                                {
                                    Count1++;
                                    NodeExistsChecked1(node, MainMenuDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(MainMenuDtData.Rows[i]["ICount"]));
                                }
                            }
                        }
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

        private void NodeExistsChecked1(TreeNode node, String key, Int16 DtCount)
        {
            foreach (TreeNode subNode in node.Nodes)
            {
                String SubParent = "";
                if (subNode.Parent != null)
                {
                    SubParent = subNode.Parent.Text;
                }
                else
                {
                    SubParent = "";
                }
                if (subNode.Text == key && DtCount == Count1)
                {
                    subNode.Checked = true;
                    Count1++;
                    NodeExistsChecked1(subNode, key, DtCount);
                    Count1--;
                }
                else if (subNode.Nodes.Count > 0)
                {
                    Count1++;
                    NodeExistsChecked1(subNode, key, DtCount);
                    Count1--;
                }
            }
        }

        private void NodeExistsChecked(TreeNode node, String key, Int16 DtCount, String Parent)
        {
            foreach (TreeNode subNode in node.Nodes)
            {
                String SubParent = "";
                if (subNode.Parent != null)
                {
                    SubParent = subNode.Parent.Text;
                }
                else
                {
                    SubParent = "";
                }
                if (subNode.Text == key && DtCount == Count1 && SubParent == Parent)
                {
                    subNode.Checked = true;
                    Count1++;
                    NodeExistsChecked(subNode, key, DtCount, Parent);
                    Count1--;
                }
                else if (subNode.Nodes.Count > 0)
                {
                    Count1++;
                    NodeExistsChecked(subNode, key, DtCount, Parent);
                    Count1--;
                }
            }
        }

        private void MainTree_AfterCheck(object sender, TreeViewEventArgs e)
        {
            try
            {
                if (e.Action != TreeViewAction.Unknown)
                {
                    if (e.Node.Nodes.Count > 0)
                    {
                        CheckAllChildNodes(e.Node, e.Node.Checked);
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

        private void SubTree_AfterCheck(object sender, TreeViewEventArgs e)
        {
            try
            {
                if (e.Action != TreeViewAction.Unknown)
                {
                    if (e.Node.Nodes.Count > 0)
                    {
                        CheckAllChildNodes(e.Node, e.Node.Checked);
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

        private void CheckAllChildNodes(TreeNode treeNode, bool nodeChecked)
        {
            foreach (TreeNode node in treeNode.Nodes)
            {
                node.Checked = nodeChecked;
                if (node.Nodes.Count > 0)
                {
                    CheckAllChildNodes(node, nodeChecked);
                }
            }
        }

        private void NodeExists(TreeNode node, string key, String NewNode)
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

        private void MainTree_AfterSelect(object sender, TreeViewEventArgs e)
        {
            try
            {
                if (MainTree.SelectedNode.Checked == true)
                {
                    //#region TimeSheet
                    //if (MainTree.SelectedNode.Text == "Time Sheet")
                    //{
                    //    FrmTimeSheetMDIParent TimeSheetMDIParent = new FrmTimeSheetMDIParent();
                    //    SubTree.Nodes.Clear();
                    //    SubTree.Nodes.Add("Time Sheet");
                    //    DataTable TimeSheetDt = new DataTable();
                    //    TimeSheetDt = TimeSheetMDIParent.MainItems();

                    //    for (int i = 0; i < TimeSheetDt.Rows.Count; i++)
                    //    {
                    //        if (TimeSheetDt.Rows[i]["Flag"].ToString() == "0")
                    //        {
                    //            SubTree.Nodes[0].Nodes.Add(TimeSheetDt.Rows[i]["ItemName"].ToString());
                    //        }
                    //        else
                    //        {
                    //            foreach (TreeNode node in SubTree.Nodes)
                    //            {
                    //                if (node.Text == TimeSheetDt.Rows[i]["Parent"].ToString())
                    //                {
                    //                    node.Nodes.Add(TimeSheetDt.Rows[i]["ItemName"].ToString());
                    //                }
                    //                else
                    //                {
                    //                    NodeExists(node, TimeSheetDt.Rows[i]["Parent"].ToString(), TimeSheetDt.Rows[i]["ItemName"].ToString());
                    //                }
                    //            }
                    //        }
                    //    }
                    //    foreach (TreeNode node in SubTree.Nodes)
                    //    {
                    //        foreach (TreeNode Subnode in node.Nodes)
                    //        {
                    //            if (Subnode.Text == "Reports")
                    //            {
                    //                break;
                    //            }
                    //            else
                    //            {
                    //                foreach (TreeNode Subnode1 in Subnode.Nodes)
                    //                {
                    //                    Subnode1.Nodes.Add("Update");
                    //                    Subnode1.Nodes.Add("Delete");
                    //                }
                    //            }
                    //        }
                    //    }
                    //    for (int i = 0; i < TimeSheetDtData.Rows.Count; i++)
                    //    {
                    //        foreach (TreeNode node in SubTree.Nodes)
                    //        {
                    //            Count1 = 0;
                    //            String Parent = "";
                    //            if (node.Parent != null)
                    //            {
                    //                Parent = node.Parent.Text;
                    //            }
                    //            else
                    //            {
                    //                Parent = "";
                    //            }
                    //            if (node.Text == TimeSheetDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(TimeSheetDtData.Rows[i]["Count"]) == Count1 && TimeSheetDtData.Rows[i]["Parent"].ToString() == Parent)
                    //            {
                    //                node.Checked = true;
                    //            }
                    //            else
                    //            {
                    //                Count1++;
                    //                NodeExistsChecked(node, TimeSheetDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(TimeSheetDtData.Rows[i]["Count"]), TimeSheetDtData.Rows[i]["Parent"].ToString());
                    //            }
                    //        }
                    //    }
                    //}
                    ////else
                    //#endregion
                    #region payroll
                     if (MainTree.SelectedNode.Text == "Payroll")
                    {
                        //FrmPayrollMDInew PayrollMDIParent = new FrmPayrollMDInew();
                        //SubTree.Nodes.Clear();
                        //SubTree.Nodes.Add("Payroll");
                        //DataTable PayrollDt = new DataTable();
                        //PayrollDt = PayrollMDIParent.MainItems();

                        //for (int i = 0; i < PayrollDt.Rows.Count; i++)
                        //{
                        //    if (PayrollDt.Rows[i]["Flag"].ToString() == "0")
                        //    {
                        //        SubTree.Nodes[0].Nodes.Add(PayrollDt.Rows[i]["ItemName"].ToString());
                        //    }
                        //    else
                        //    {
                        //        foreach (TreeNode node in SubTree.Nodes)
                        //        {
                        //            if (node.Text == PayrollDt.Rows[i]["Parent"].ToString())
                        //            {
                        //                node.Nodes.Add(PayrollDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //            else
                        //            {
                        //                NodeExists(node, PayrollDt.Rows[i]["Parent"].ToString(), PayrollDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //        }
                        //    }
                        //}
                        //foreach (TreeNode node in SubTree.Nodes)
                        //{
                        //    foreach (TreeNode Subnode in node.Nodes)
                        //    {
                        //        if (Subnode.Text == "Reports")
                        //        {
                        //            break;
                        //        }
                        //        else
                        //        {
                        //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                        //            {
                        //                Subnode1.Nodes.Add("Update");
                        //                Subnode1.Nodes.Add("Delete");
                        //            }
                        //        }
                        //    }
                        //}
                        //for (int i = 0; i < PayrollDtData.Rows.Count; i++)
                        //{
                        //    foreach (TreeNode node in SubTree.Nodes)
                        //    {
                        //        Count1 = 0;
                        //        String Parent = "";
                        //        if (node.Parent != null)
                        //        {
                        //            Parent = node.Parent.Text;
                        //        }
                        //        else
                        //        {
                        //            Parent = "";
                        //        }
                        //        if (node.Text == PayrollDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(PayrollDtData.Rows[i]["Count"]) == Count1 && PayrollDtData.Rows[i]["Parent"].ToString() == Parent)
                        //        {
                        //            node.Checked = true;
                        //        }
                        //        else
                        //        {
                        //            Count1++;
                        //            NodeExistsChecked(node, PayrollDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(PayrollDtData.Rows[i]["Count"]), PayrollDtData.Rows[i]["Parent"].ToString());
                        //        }
                        //    }
                        //}
                    }
                    #endregion
                  
                    #region purchase
                   else if (MainTree.SelectedNode.Text == "Purchase")
                    {
                        //FrmPurchaseMDIParent PurchaseMDIParent = new FrmPurchaseMDIParent();
                        //SubTree.Nodes.Clear();
                        //SubTree.Nodes.Add("Purchase");
                        //DataTable PurchaseDt = new DataTable();
                        //PurchaseDt = PurchaseMDIParent.MainItems();

                        //for (int i = 0; i < PurchaseDt.Rows.Count; i++)
                        //{
                        //    if (PurchaseDt.Rows[i]["Flag"].ToString() == "0")
                        //    {
                        //        SubTree.Nodes[0].Nodes.Add(PurchaseDt.Rows[i]["ItemName"].ToString());
                        //    }
                        //    else
                        //    {
                        //        foreach (TreeNode node in SubTree.Nodes)
                        //        {
                        //            if (node.Text == PurchaseDt.Rows[i]["Parent"].ToString())
                        //            {
                        //                node.Nodes.Add(PurchaseDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //            else
                        //            {
                        //                NodeExists(node, PurchaseDt.Rows[i]["Parent"].ToString(), PurchaseDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //        }
                        //    }
                        //}
                        //foreach (TreeNode node in SubTree.Nodes)
                        //{
                        //    foreach (TreeNode Subnode in node.Nodes)
                        //    {
                        //        if (Subnode.Text == "Reports")
                        //        {
                        //            break;
                        //        }
                        //        else
                        //        {
                        //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                        //            {
                        //                Subnode1.Nodes.Add("Update");
                        //                Subnode1.Nodes.Add("Delete");
                        //            }
                        //        }
                        //    }
                        //}
                        //for (int i = 0; i < PurchaseDtData.Rows.Count; i++)
                        //{
                        //    foreach (TreeNode node in SubTree.Nodes)
                        //    {
                        //        Count1 = 0;
                        //        String Parent = "";
                        //        if (node.Parent != null)
                        //        {
                        //            Parent = node.Parent.Text;
                        //        }
                        //        else
                        //        {
                        //            Parent = "";
                        //        }
                        //        if (node.Text == PurchaseDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(PurchaseDtData.Rows[i]["Count"]) == Count1 && PurchaseDtData.Rows[i]["Parent"].ToString() == Parent)
                        //        {
                        //            node.Checked = true;
                        //        }
                        //        else
                        //        {
                        //            Count1++;
                        //            NodeExistsChecked(node, PurchaseDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(PurchaseDtData.Rows[i]["Count"]), PurchaseDtData.Rows[i]["Parent"].ToString());
                        //        }
                        //    }
                        //}
                    }
                    #endregion
                    
                    #region accounts
                    else if (MainTree.SelectedNode.Text == "Accounts")
                    {
                        //FrmAccountsMDIParent AccountsMDIParent = new FrmAccountsMDIParent();
                        //SubTree.Nodes.Clear();
                        //SubTree.Nodes.Add("Accounts");
                        //DataTable AccountDt = new DataTable();
                        //AccountDt = AccountsMDIParent.MainItems();

                        //for (int i = 0; i < AccountDt.Rows.Count; i++)
                        //{
                        //    if (AccountDt.Rows[i]["Flag"].ToString() == "0")
                        //    {
                        //        SubTree.Nodes[0].Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                        //    }
                        //    else
                        //    {
                        //        foreach (TreeNode node in SubTree.Nodes)
                        //        {
                        //            if (node.Text == AccountDt.Rows[i]["Parent"].ToString())
                        //            {
                        //                node.Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //            else
                        //            {
                        //                NodeExists(node, AccountDt.Rows[i]["Parent"].ToString(), AccountDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //        }
                        //    }
                        //}
                        //foreach (TreeNode node in SubTree.Nodes)
                        //{
                        //    foreach (TreeNode Subnode in node.Nodes)
                        //    {
                        //        if (Subnode.Text == "Reports")
                        //        {
                        //            break;
                        //        }
                        //        else
                        //        {
                        //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                        //            {
                        //                Subnode1.Nodes.Add("Update");
                        //                Subnode1.Nodes.Add("Delete");
                        //            }
                        //        }
                        //    }
                        //}
                        //for (int i = 0; i < AccountsDtData.Rows.Count; i++)
                        //{
                        //    foreach (TreeNode node in SubTree.Nodes)
                        //    {
                        //        Count1 = 0;
                        //        String Parent = "";
                        //        if (node.Parent != null)
                        //        {
                        //            Parent = node.Parent.Text;
                        //        }
                        //        else
                        //        {
                        //            Parent = "";
                        //        }
                        //        if (node.Text == AccountsDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(AccountsDtData.Rows[i]["Count"]) == Count1 && AccountsDtData.Rows[i]["Parent"].ToString() == Parent)
                        //        {
                        //            node.Checked = true;
                        //        }
                        //        else
                        //        {
                        //            Count1++;
                        //            NodeExistsChecked(node, AccountsDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(AccountsDtData.Rows[i]["Count"]), AccountsDtData.Rows[i]["Parent"].ToString());
                        //        }
                        //    }
                        //}
                    }
                    #endregion
                    
                          
                    #region sales
                    else if (MainTree.SelectedNode.Text == "Sales")
                    {
                        //FrmSalesMDIParent SalesMDIParent = new FrmSalesMDIParent();
                        //SubTree.Nodes.Clear();
                        //SubTree.Nodes.Add("Sales");
                        //DataTable SalesDt = new DataTable();
                        //SalesDt = SalesMDIParent.MainItems();

                        //for (int i = 0; i < SalesDt.Rows.Count; i++)
                        //{
                        //    if (SalesDt.Rows[i]["Flag"].ToString() == "0")
                        //    {
                        //        SubTree.Nodes[0].Nodes.Add(SalesDt.Rows[i]["ItemName"].ToString());
                        //    }
                        //    else
                        //    {
                        //        foreach (TreeNode node in SubTree.Nodes)
                        //        {
                        //            if (node.Text == SalesDt.Rows[i]["Parent"].ToString())
                        //            {
                        //                node.Nodes.Add(SalesDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //            else
                        //            {
                        //                NodeExists(node, SalesDt.Rows[i]["Parent"].ToString(), SalesDt.Rows[i]["ItemName"].ToString());
                        //            }
                        //        }
                        //    }
                        //}
                        //foreach (TreeNode node in SubTree.Nodes)
                        //{
                        //    foreach (TreeNode Subnode in node.Nodes)
                        //    {
                        //        if (Subnode.Text == "Reports")
                        //        {
                        //            break;
                        //        }
                        //        else
                        //        {
                        //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                        //            {
                        //                Subnode1.Nodes.Add("Update");
                        //                Subnode1.Nodes.Add("Delete");
                        //            }
                        //        }
                        //    }
                        //}
                        //for (int i = 0; i < SalesDtData.Rows.Count; i++)
                        //{
                        //    foreach (TreeNode node in SubTree.Nodes)
                        //    {
                        //        Count1 = 0;
                        //        String Parent = "";
                        //        if (node.Parent != null)
                        //        {
                        //            Parent = node.Parent.Text;
                        //        }
                        //        else
                        //        {
                        //            Parent = "";
                        //        }
                        //        if (node.Text == SalesDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(SalesDtData.Rows[i]["Count"]) == Count1 && SalesDtData.Rows[i]["Parent"].ToString() == Parent)
                        //        {
                        //            node.Checked = true;
                        //        }
                        //        else
                        //        {
                        //            Count1++;
                        //            NodeExistsChecked(node, SalesDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(SalesDtData.Rows[i]["Count"]), SalesDtData.Rows[i]["Parent"].ToString());
                        //        }
                        //    }
                        //}
                    }
                    #endregion


                     #region Stores
                     else if (MainTree.SelectedNode.Text == "Stores")
                     {
                         //FrmAccountsMDIParent AccountsMDIParent = new FrmAccountsMDIParent();
                         //SubTree.Nodes.Clear();
                         //SubTree.Nodes.Add("Accounts");
                         //DataTable AccountDt = new DataTable();
                         //AccountDt = AccountsMDIParent.MainItems();

                         //for (int i = 0; i < AccountDt.Rows.Count; i++)
                         //{
                         //    if (AccountDt.Rows[i]["Flag"].ToString() == "0")
                         //    {
                         //        SubTree.Nodes[0].Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                         //    }
                         //    else
                         //    {
                         //        foreach (TreeNode node in SubTree.Nodes)
                         //        {
                         //            if (node.Text == AccountDt.Rows[i]["Parent"].ToString())
                         //            {
                         //                node.Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                         //            }
                         //            else
                         //            {
                         //                NodeExists(node, AccountDt.Rows[i]["Parent"].ToString(), AccountDt.Rows[i]["ItemName"].ToString());
                         //            }
                         //        }
                         //    }
                         //}
                         //foreach (TreeNode node in SubTree.Nodes)
                         //{
                         //    foreach (TreeNode Subnode in node.Nodes)
                         //    {
                         //        if (Subnode.Text == "Reports")
                         //        {
                         //            break;
                         //        }
                         //        else
                         //        {
                         //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                         //            {
                         //                Subnode1.Nodes.Add("Update");
                         //                Subnode1.Nodes.Add("Delete");
                         //            }
                         //        }
                         //    }
                         //}
                         //for (int i = 0; i < AccountsDtData.Rows.Count; i++)
                         //{
                         //    foreach (TreeNode node in SubTree.Nodes)
                         //    {
                         //        Count1 = 0;
                         //        String Parent = "";
                         //        if (node.Parent != null)
                         //        {
                         //            Parent = node.Parent.Text;
                         //        }
                         //        else
                         //        {
                         //            Parent = "";
                         //        }
                         //        if (node.Text == AccountsDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(AccountsDtData.Rows[i]["Count"]) == Count1 && AccountsDtData.Rows[i]["Parent"].ToString() == Parent)
                         //        {
                         //            node.Checked = true;
                         //        }
                         //        else
                         //        {
                         //            Count1++;
                         //            NodeExistsChecked(node, AccountsDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(AccountsDtData.Rows[i]["Count"]), AccountsDtData.Rows[i]["Parent"].ToString());
                         //        }
                         //    }
                         //}
                     }
                     #endregion


                     #region Production
                     else if (MainTree.SelectedNode.Text == "Production")
                     {
                         //FrmAccountsMDIParent AccountsMDIParent = new FrmAccountsMDIParent();
                         //SubTree.Nodes.Clear();
                         //SubTree.Nodes.Add("Accounts");
                         //DataTable AccountDt = new DataTable();
                         //AccountDt = AccountsMDIParent.MainItems();

                         //for (int i = 0; i < AccountDt.Rows.Count; i++)
                         //{
                         //    if (AccountDt.Rows[i]["Flag"].ToString() == "0")
                         //    {
                         //        SubTree.Nodes[0].Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                         //    }
                         //    else
                         //    {
                         //        foreach (TreeNode node in SubTree.Nodes)
                         //        {
                         //            if (node.Text == AccountDt.Rows[i]["Parent"].ToString())
                         //            {
                         //                node.Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                         //            }
                         //            else
                         //            {
                         //                NodeExists(node, AccountDt.Rows[i]["Parent"].ToString(), AccountDt.Rows[i]["ItemName"].ToString());
                         //            }
                         //        }
                         //    }
                         //}
                         //foreach (TreeNode node in SubTree.Nodes)
                         //{
                         //    foreach (TreeNode Subnode in node.Nodes)
                         //    {
                         //        if (Subnode.Text == "Reports")
                         //        {
                         //            break;
                         //        }
                         //        else
                         //        {
                         //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                         //            {
                         //                Subnode1.Nodes.Add("Update");
                         //                Subnode1.Nodes.Add("Delete");
                         //            }
                         //        }
                         //    }
                         //}
                         //for (int i = 0; i < AccountsDtData.Rows.Count; i++)
                         //{
                         //    foreach (TreeNode node in SubTree.Nodes)
                         //    {
                         //        Count1 = 0;
                         //        String Parent = "";
                         //        if (node.Parent != null)
                         //        {
                         //            Parent = node.Parent.Text;
                         //        }
                         //        else
                         //        {
                         //            Parent = "";
                         //        }
                         //        if (node.Text == AccountsDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(AccountsDtData.Rows[i]["Count"]) == Count1 && AccountsDtData.Rows[i]["Parent"].ToString() == Parent)
                         //        {
                         //            node.Checked = true;
                         //        }
                         //        else
                         //        {
                         //            Count1++;
                         //            NodeExistsChecked(node, AccountsDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(AccountsDtData.Rows[i]["Count"]), AccountsDtData.Rows[i]["Parent"].ToString());
                         //        }
                         //    }
                         //}
                     }
                     #endregion

                     #region Quality
                     else if (MainTree.SelectedNode.Text == "Quality")
                     {
                         //FrmAccountsMDIParent AccountsMDIParent = new FrmAccountsMDIParent();
                         //SubTree.Nodes.Clear();
                         //SubTree.Nodes.Add("Accounts");
                         //DataTable AccountDt = new DataTable();
                         //AccountDt = AccountsMDIParent.MainItems();

                         //for (int i = 0; i < AccountDt.Rows.Count; i++)
                         //{
                         //    if (AccountDt.Rows[i]["Flag"].ToString() == "0")
                         //    {
                         //        SubTree.Nodes[0].Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                         //    }
                         //    else
                         //    {
                         //        foreach (TreeNode node in SubTree.Nodes)
                         //        {
                         //            if (node.Text == AccountDt.Rows[i]["Parent"].ToString())
                         //            {
                         //                node.Nodes.Add(AccountDt.Rows[i]["ItemName"].ToString());
                         //            }
                         //            else
                         //            {
                         //                NodeExists(node, AccountDt.Rows[i]["Parent"].ToString(), AccountDt.Rows[i]["ItemName"].ToString());
                         //            }
                         //        }
                         //    }
                         //}
                         //foreach (TreeNode node in SubTree.Nodes)
                         //{
                         //    foreach (TreeNode Subnode in node.Nodes)
                         //    {
                         //        if (Subnode.Text == "Reports")
                         //        {
                         //            break;
                         //        }
                         //        else
                         //        {
                         //            foreach (TreeNode Subnode1 in Subnode.Nodes)
                         //            {
                         //                Subnode1.Nodes.Add("Update");
                         //                Subnode1.Nodes.Add("Delete");
                         //            }
                         //        }
                         //    }
                         //}
                         //for (int i = 0; i < AccountsDtData.Rows.Count; i++)
                         //{
                         //    foreach (TreeNode node in SubTree.Nodes)
                         //    {
                         //        Count1 = 0;
                         //        String Parent = "";
                         //        if (node.Parent != null)
                         //        {
                         //            Parent = node.Parent.Text;
                         //        }
                         //        else
                         //        {
                         //            Parent = "";
                         //        }
                         //        if (node.Text == AccountsDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(AccountsDtData.Rows[i]["Count"]) == Count1 && AccountsDtData.Rows[i]["Parent"].ToString() == Parent)
                         //        {
                         //            node.Checked = true;
                         //        }
                         //        else
                         //        {
                         //            Count1++;
                         //            NodeExistsChecked(node, AccountsDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(AccountsDtData.Rows[i]["Count"]), AccountsDtData.Rows[i]["Parent"].ToString());
                         //        }
                         //    }
                         //}
                     }
                     #endregion


                    #region personal profile
                    else if (MainTree.SelectedNode.Text == "Personal Profile")
                    {
                        FrmPersonalMDIParent ProfileMDIParent = new FrmPersonalMDIParent();
                        SubTree.Nodes.Clear();
                        SubTree.Nodes.Add("Personal Profile");
                        DataTable ProfileDt = new DataTable();
                        ProfileDt = ProfileMDIParent.MainItems();

                        for (int i = 0; i < ProfileDt.Rows.Count; i++)
                        {
                            if (ProfileDt.Rows[i]["Flag"].ToString() == "0")
                            {
                                SubTree.Nodes[0].Nodes.Add(ProfileDt.Rows[i]["ItemName"].ToString());
                            }
                            else
                            {
                                foreach (TreeNode node in SubTree.Nodes)
                                {
                                    if (node.Text == ProfileDt.Rows[i]["Parent"].ToString())
                                    {
                                        node.Nodes.Add(ProfileDt.Rows[i]["ItemName"].ToString());
                                    }
                                    else
                                    {
                                        NodeExists(node, ProfileDt.Rows[i]["Parent"].ToString(), ProfileDt.Rows[i]["ItemName"].ToString());
                                    }
                                }
                            }
                        }
                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            foreach (TreeNode Subnode in node.Nodes)
                            {
                                if (Subnode.Text == "Reports")
                                {
                                    break;
                                }
                                else
                                {
                                    foreach (TreeNode Subnode1 in Subnode.Nodes)
                                    {
                                        Subnode1.Nodes.Add("Update");
                                        Subnode1.Nodes.Add("Delete");
                                    }
                                }
                            }
                        }
                        for (int i = 0; i < ProfileDtData.Rows.Count; i++)
                        {
                            foreach (TreeNode node in SubTree.Nodes)
                            {
                                Count1 = 0;
                                String Parent = "";
                                if (node.Parent != null)
                                {
                                    Parent = node.Parent.Text;
                                }
                                else
                                {
                                    Parent = "";
                                }
                                if (node.Text == ProfileDtData.Rows[i]["MenuName"].ToString() && Convert.ToInt16(ProfileDtData.Rows[i]["Count"]) == Count1 && ProfileDtData.Rows[i]["Parent"].ToString() == Parent)
                                {
                                    node.Checked = true;
                                }
                                else
                                {
                                    Count1++;
                                    NodeExistsChecked(node, ProfileDtData.Rows[i]["MenuName"].ToString(), Convert.ToInt16(ProfileDtData.Rows[i]["Count"]), ProfileDtData.Rows[i]["Parent"].ToString());
                                }
                            }
                        }
                    }
                    #endregion
                    else
                    {
                        SubTree.Nodes.Clear();
                    }
                }
                else
                {
                    SubTree.Nodes.Clear();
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

        private void NodeExistsCheckedSubNodeMain(TreeNode node, DataTable DtData, DataRow DRow)
        {
            foreach (TreeNode subNode in node.Nodes)
            {
                if (subNode.Checked == true)
                {
                    DRow = DtData.NewRow();
                    if (StrAction == "Save")
                    {
                        DRow["UserType"] = CmbUserType.Text;
                        DRow["UserName"] = TxtUserName.Text;
                        DRow["Password"] = BR.EncryptData("SWOTMAYA", TxtPassword.Text);
                        DRow["DepartmentCode"] = TxtDepartmentCode.Text;
                        DRow["EmployeeCode"] = TxtEmployeeCode.Text;
                    }
                    else
                    {
                        DRow["UserType"] = CmbUserType.Text;
                        DRow["UserName"] = TxtUserName.Text;
                        if (TxtNewPassword.Text != "")
                        {
                            DRow["Password"] = BR.EncryptData("SWOTMAYA",TxtNewPassword.Text);
                        }
                        else
                        {
                            String Password = "";
                            Password = BR.DecryptData("SWOTMAYA", SW.SWGetTblFld("Password", "Tbl_LoginDetails", "UserType", CmbUserType.Text, "UserName", TxtUserName.Text, "", ""));
                            DRow["Password"] = BR.EncryptData("SWOTMAYA",Password.ToString());
                        }
                        DRow["DepartmentCode"] = TxtDepartmentCode.Text;
                        DRow["EmployeeCode"] = TxtEmployeeCode.Text;
                    } 
                    String ChkStatus;
                    if (ChkInActive.Checked == true)
                    {
                        ChkStatus = "InActive";
                    }
                    else
                    {
                        ChkStatus = "Active";
                    }
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow["Status"] = ChkStatus;
                    DRow["MenuName"] = subNode.Text;
                    DRow["ICount"] = Count;
                    DtData.Rows.Add(DRow);
                    Count++;
                    NodeExistsCheckedSubNodeMain(subNode, DtData, DRow);
                    Count--;
                }
                else if (subNode.Nodes.Count > 0)
                {
                    Count++;
                    NodeExistsCheckedSubNodeMain(subNode, DtData, DRow);
                    Count--;
                }
            }
        }

        private void NodeExistsCheckedSubNode(TreeNode node, DataTable DtData, DataRow DRow)
        {
            foreach (TreeNode subNode in node.Nodes)
            {
                if (subNode.Checked == true)
                {
                    DRow = DtData.NewRow();
                    DRow["UserType"] = CmbUserType.Text;
                    DRow["UserName"] = TxtUserName.Text;
                    DRow["MenuName"] = subNode.Text;
                    if (subNode.Parent != null)
                    {
                        DRow["Parent"] = subNode.Parent.Text;
                    }
                    else
                    {
                        DRow["Parent"] = "";
                    }
                    DRow["Count"] = Count;
                    DRow["IUpdate"] = StrUpdate.ToString();
                    DRow["IDelete"] = StrDelete.ToString();
                    DtData.Rows.Add(DRow);
                    Count++;
                    NodeExistsCheckedSubNode(subNode, DtData, DRow);
                    Count--;
                }
                else if (subNode.Nodes.Count > 0)
                {
                    Count++;
                    NodeExistsCheckedSubNode(subNode, DtData, DRow);
                    Count--;
                }
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (ChkUpdate.Checked == true)
                {
                    StrUpdate = "1";
                }
                else
                {
                    StrUpdate = "0";
                }
                if (ChkDelete.Checked == true)
                {
                    StrDelete = "1";
                }
                else
                {
                    StrDelete = "0";
                }
                //////*****  Main Menu  ******//////////

                MainMenuDtData.Rows.Clear();

                foreach (TreeNode node in MainTree.Nodes)
                {
                    Count = 0;
                    if (node.Checked == true)
                    {
                        MainMenuDRow = MainMenuDtData.NewRow();
                        if (StrAction == "Save")
                        {
                            MainMenuDRow["UserType"] = CmbUserType.Text;
                            MainMenuDRow["UserName"] = TxtUserName.Text;
                            MainMenuDRow["Password"] = BR.EncryptData("SWOTMAYA",TxtPassword.Text);
                            MainMenuDRow["DepartmentCode"] = TxtDepartmentCode.Text;
                            MainMenuDRow["EmployeeCode"] = TxtEmployeeCode.Text;
                        }
                        else
                        {
                            MainMenuDRow["UserType"] = CmbUserType.Text;
                            MainMenuDRow["UserName"] = TxtUserName.Text;
                            if (TxtNewPassword.Text != "" && TxtNewPassword.Text != null)
                            {
                                MainMenuDRow["Password"] = BR.EncryptData("SWOTMAYA",TxtNewPassword.Text);
                            }
                            else
                            {
                                String Password = "";
                                Password = BR.DecryptData("SWOTMAYA",SW.SWGetTblFld("Password", "Tbl_LoginDetails", "UserType", CmbUserType.Text, "UserName", TxtUserName.Text, "", ""));
                                MainMenuDRow["Password"] = BR.EncryptData("SWOTMAYA",Password);
                            }
                            MainMenuDRow["DepartmentCode"] = TxtDepartmentCode.Text;
                            MainMenuDRow["EmployeeCode"] = TxtEmployeeCode.Text;
                        }
                        MainMenuDRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                        MainMenuDRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                        String ChkStatus;
                        if (ChkInActive.Checked == true)
                        {
                            ChkStatus = "InActive";
                        }
                        else
                        {
                            ChkStatus = "Active";
                        }
                        MainMenuDRow["Status"] = ChkStatus;
                        MainMenuDRow["MenuName"] = node.Text;
                        MainMenuDRow["ICount"] = Count;
                        MainMenuDtData.Rows.Add(MainMenuDRow);
                        Count++;
                        NodeExistsCheckedSubNodeMain(node, MainMenuDtData, MainMenuDRow);
                    }
                    else
                    {
                        Count++;
                        NodeExistsCheckedSubNodeMain(node, MainMenuDtData, MainMenuDRow);
                    }
                }

                if (SubTree.Nodes.Count > 0)
                {

                    //////*****  Time Sheet  ******//////////

                    if (SubTree.Nodes[0].Text == "Time Sheet")
                    {
                        TimeSheetDtData.Rows.Clear();

                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            Count = 0;
                            if (node.Checked == true)
                            {
                                TimeSheetDRow = TimeSheetDtData.NewRow();
                                TimeSheetDRow["UserType"] = CmbUserType.Text;
                                TimeSheetDRow["UserName"] = TxtUserName.Text;
                                TimeSheetDRow["MenuName"] = node.Text;
                                if (node.Parent != null)
                                {
                                    TimeSheetDRow["Parent"] = node.Parent.Text;
                                }
                                else
                                {
                                    TimeSheetDRow["Parent"] = "";
                                }
                                TimeSheetDRow["Count"] = Count;
                                TimeSheetDRow["IUpdate"] = StrUpdate.ToString();
                                TimeSheetDRow["IDelete"] = StrDelete.ToString();
                                TimeSheetDtData.Rows.Add(TimeSheetDRow);
                                Count++;
                                NodeExistsCheckedSubNode(node, TimeSheetDtData, TimeSheetDRow);
                            }
                            else
                            {
                                Count++;
                                NodeExistsCheckedSubNode(node, TimeSheetDtData, TimeSheetDRow);
                            }
                        }
                    }

                    //////*****  Payroll  ******//////////

                    else if (SubTree.Nodes[0].Text == "Payroll")
                    {
                        PayrollDtData.Rows.Clear();

                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            Count = 0;
                            if (node.Checked == true)
                            {
                                PayrollDRow = PayrollDtData.NewRow();
                                PayrollDRow["UserType"] = CmbUserType.Text;
                                PayrollDRow["UserName"] = TxtUserName.Text;
                                PayrollDRow["MenuName"] = node.Text;
                                if (node.Parent != null)
                                {
                                    PayrollDRow["Parent"] = node.Parent.Text;
                                }
                                else
                                {
                                    PayrollDRow["Parent"] = "";
                                }
                                PayrollDRow["Count"] = Count;
                                PayrollDRow["IUpdate"] = StrUpdate.ToString();
                                PayrollDRow["IDelete"] = StrDelete.ToString();
                                PayrollDtData.Rows.Add(PayrollDRow);
                                Count++;
                                NodeExistsCheckedSubNode(node, PayrollDtData, PayrollDRow);
                            }
                            else
                            {
                                Count++;
                                NodeExistsCheckedSubNode(node, PayrollDtData, PayrollDRow);
                            }
                        }
                    }

                    //////*****  Purchase  ******//////////

                    else if (SubTree.Nodes[0].Text == "Purchase")
                    {
                        PurchaseDtData.Rows.Clear();

                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            Count = 0;
                            if (node.Checked == true)
                            {
                                PurchaseDRow = PurchaseDtData.NewRow();
                                PurchaseDRow["UserType"] = CmbUserType.Text;
                                PurchaseDRow["UserName"] = TxtUserName.Text;
                                PurchaseDRow["MenuName"] = node.Text;
                                if (node.Parent != null)
                                {
                                    PurchaseDRow["Parent"] = node.Parent.Text;
                                }
                                else
                                {
                                    PurchaseDRow["Parent"] = "";
                                }
                                PurchaseDRow["Count"] = Count;
                                PurchaseDRow["IUpdate"] = StrUpdate.ToString();
                                PurchaseDRow["IDelete"] = StrDelete.ToString();
                                PurchaseDtData.Rows.Add(PurchaseDRow);
                                Count++;
                                NodeExistsCheckedSubNode(node, PurchaseDtData, PurchaseDRow);
                            }
                            else
                            {
                                Count++;
                                NodeExistsCheckedSubNode(node, PurchaseDtData, PurchaseDRow);
                            }
                        }
                    }

                    //////*****  Accounts Menu  ******//////////

                    else if (SubTree.Nodes[0].Text == "Accounts")
                    {
                        AccountsDtData.Rows.Clear();

                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            Count = 0;
                            if (node.Checked == true)
                            {
                                AccountsDRow = AccountsDtData.NewRow();
                                AccountsDRow["UserType"] = CmbUserType.Text;
                                AccountsDRow["UserName"] = TxtUserName.Text;
                                AccountsDRow["MenuName"] = node.Text;
                                if (node.Parent != null)
                                {
                                    AccountsDRow["Parent"] = node.Parent.Text;
                                }
                                else
                                {
                                    AccountsDRow["Parent"] = "";
                                }
                                AccountsDRow["Count"] = Count;
                                AccountsDRow["IUpdate"] = StrUpdate.ToString();
                                AccountsDRow["IDelete"] = StrDelete.ToString();
                                AccountsDtData.Rows.Add(AccountsDRow);
                                Count++;
                                NodeExistsCheckedSubNode(node, AccountsDtData, AccountsDRow);
                            }
                            else
                            {
                                Count++;
                                NodeExistsCheckedSubNode(node, AccountsDtData, AccountsDRow);
                            }
                        }
                    }

                    //////*****  Sales  ******//////////

                    else if (SubTree.Nodes[0].Text == "Sales")
                    {
                        SalesDtData.Rows.Clear();

                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            Count = 0;
                            if (node.Checked == true)
                            {
                                SalesDRow = SalesDtData.NewRow();
                                SalesDRow["UserType"] = CmbUserType.Text;
                                SalesDRow["UserName"] = TxtUserName.Text;
                                SalesDRow["MenuName"] = node.Text;
                                if (node.Parent != null)
                                {
                                    SalesDRow["Parent"] = node.Parent.Text;
                                }
                                else
                                {
                                    SalesDRow["Parent"] = "";
                                }
                                SalesDRow["Count"] = Count;
                                SalesDRow["IUpdate"] = StrUpdate.ToString();
                                SalesDRow["IDelete"] = StrDelete.ToString();
                                SalesDtData.Rows.Add(SalesDRow);
                                Count++;
                                NodeExistsCheckedSubNode(node, SalesDtData, SalesDRow);
                            }
                            else
                            {
                                Count++;
                                NodeExistsCheckedSubNode(node, SalesDtData, SalesDRow);
                            }
                        }
                    }

                    //////*****  Personal Profile  ******//////////

                    else if (SubTree.Nodes[0].Text == "Personal Profile")
                    {
                        ProfileDtData.Rows.Clear();

                        foreach (TreeNode node in SubTree.Nodes)
                        {
                            Count = 0;
                            if (node.Checked == true)
                            {
                                ProfileDRow = ProfileDtData.NewRow();
                                ProfileDRow["UserType"] = CmbUserType.Text;
                                ProfileDRow["UserName"] = TxtUserName.Text;
                                ProfileDRow["MenuName"] = node.Text;
                                if (node.Parent != null)
                                {
                                    ProfileDRow["Parent"] = node.Parent.Text;
                                }
                                else
                                {
                                    ProfileDRow["Parent"] = "";
                                }
                                ProfileDRow["Count"] = Count;
                                ProfileDRow["IUpdate"] = StrUpdate.ToString();
                                ProfileDRow["IDelete"] = StrDelete.ToString();
                                ProfileDtData.Rows.Add(ProfileDRow);
                                Count++;
                                NodeExistsCheckedSubNode(node, ProfileDtData, ProfileDRow);
                            }
                            else
                            {
                                Count++;
                                NodeExistsCheckedSubNode(node, ProfileDtData, ProfileDRow);
                            }
                        }
                    }
                }
                SubTree.Nodes.Clear();
                ChkUpdate.Checked = false;
                ChkDelete.Checked = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel2_Click(object sender, EventArgs e)
        {
            try
            {
                this.Width = 617;
                foreach (TreeNode node in MainTree.Nodes)
                {
                    node.Checked = false;
                    if (node.Nodes.Count > 0)
                    {
                        NotChecked(node);
                    }
                }
                SubTree.Nodes.Clear();
                ChkUpdate.Checked = false;
                ChkDelete.Checked = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUserName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Tab || e.KeyCode == Keys.Enter)
                    {
                        TxtOldPassword.Focus();
                    }
                    e.Handled = true;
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

        private void CmbDepartment_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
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

        private void CmbDepartment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOldPassword_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Tab || e.KeyCode == Keys.Enter)
                    {
                        TxtNewPassword.Focus();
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

        private void TxtNewPassword_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Tab || e.KeyCode == Keys.Enter)
                    {
                        TxtConfirmNewPassword.Focus();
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

        private void FrmCreateAccount_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Create Account", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Create Account", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void CmbUserType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbUserType.Text == "Guest")
                {
                    TxtDepartmentCode.Clear();
                    TxtEmployeeCode.Clear();
                    TxtEmployeeName.Clear();
                    CmbDepartment.Text = "";
                    CmbDepartment.Tag = "";
                    CmbDepartment.Enabled = false;
                    SqlConnection con;
                    SqlCommand cmd;
                    SqlDataReader dr;
                    string qry = null;
                    int a = 0;

                    con = SW.SwotConnection();
                    con.Open();
                    qry = "Select  Count(distinct UserName) From Tbl_LoginDetails Where UserType='Guest'";
                    cmd = new SqlCommand(qry, con);
                    dr = cmd.ExecuteReader();
                    if (dr.Read())
                    {
                        a = Convert.ToInt16(dr[0].ToString());
                    }
                    dr.Close();
                    con.Close();
                    TxtEmployeeCode.Text = "G" + (a + 1).ToString();
                    TxtEmployeeName.Text = "Guest" + (a + 1).ToString();
                }
                else
                {
                    TxtDepartmentCode.Clear();
                    TxtEmployeeCode.Clear();
                    TxtEmployeeName.Clear();
                    CmbDepartment.Text = "";
                    CmbDepartment.Tag = "S Department";
                    CmbDepartment.Enabled = true;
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

        private void SubTree_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }
    }
}
