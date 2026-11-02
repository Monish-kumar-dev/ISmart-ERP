using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Security.Cryptography;



namespace SWOT_MFG
{
    public partial class UserRights : Form
    {
        public static string defaultLocation;

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        BusinessRule BR = new BusinessRule();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        private int Approval = 3;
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
        public UserRights()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void UserRights_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Admin", "User Creation");
            CmbDept();
            CmbUser.SelectedIndex = 0;
            CmbDepartment.SelectedIndex = 0;
            CmbUser.Focus();
            lr.Visible = false;
            ld.Visible = false;
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
           // GridLoad();
        }
   
        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {

                if ((SW.ChkRepeatData("Tbl_LoginDetails", "EmployeeCode", TxtEmpCode.Text)) == false)
                {
                    return;
                }
                if ((SW.ChkRepeatData("Tbl_LoginDetails", "UserName", TxtUserName.Text)) == false)
                {
                    return;
                }
            }
           // TxtDept.Text = SW.SWGet_Name("DepartmentCode", "DepartmentMaster", CmbDepartment.Text, "DepartmentName");
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("Employee", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserName", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                
               // string[] miList = checkedListBox2.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();
                for (int i = 0; i < ListBox2.Items.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["Employee"] = TxtEmpCode.Text;
                    DRow["UserName"] = TxtUserName.Text;
                    DRow["LocationCode"] = ListBox2.Items[i].ToString();
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                String ChkApproved;
                if (Inactive.Checked == true)
                {
                    ChkApproved = "InActive";
                }
                else
                {
                    ChkApproved = "Active";
                }
              //  string ts = BR.EncryptData(TxtConfirm.Text, "SWOTMAYA");
                string ts = BR.EncryptData("SWOTMAYA", TxtConfirm.Text);
                //if (StrAction == "Save")
                //{
                //    string LGCNT = BR.Decrypt(SW.SWGetTblFld("Log_Count", "Tbl_LoginCountLimit", "CompanyName", SW.strCompanyName, "", "", "", ""), "SWOT@123TECHTEAM");
                //    int M_LGCNT = Int32.Parse(LGCNT) + 1;
                //    string EGCNT = BR.Encrypt(M_LGCNT.ToString(), "SWOT@123TECHTEAM");
                //    BL.updateLoginCount(EGCNT);
                //}
            dt.Rows.Clear();
            dt = BL.UserRights(CmbUser.Text, TxtDept.Text, TxtEmpCode.Text, TxtUserName.Text, ts, TxtRoleNo.Text, ChkApproved, MdlAuto.StrUserName, SW.SWDateNow(), Type,DtAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("  " + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Admin", "User Creation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtUserName.Enabled = true;
                CmbUser.SelectedIndex = 0;
                CmbDepartment.Enabled = true;
                CmbUser.Enabled = true;
                CmbDepartment.SelectedIndex = 0;
                ListBox1.Items.Clear();
                ListBox2.Items.Clear();
   


            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {

                case "Employee":
                    SW.SWComSearch("UserRights", "EMPlOYEE", "Employee", TxtDept.Text, TxtEmpCode.Text, "", "", "", "", "", "", "");
                    break;

                case "EUserName":
                    SW.SWComSearch("UserRights", "USERUSERNAME", "EUserName",Cmbtype.Text, txtEEmpCode.Text, txtEDeptcode.Text, "", "", "", "", "", "");
                    break;

                case "EEmployee":
                    SW.SWComSearch("UserRights", "USEREMPLOYEE", "EEmployee", Cmbtype.Text, txtEDeptcode.Text, TxtUserName.Text, "", "", "", "", "", "");
                    break;

                case "EDepartment":
                    SW.SWComSearch("UserRights", "USERDEPARTMENT", "EDepartment", Cmbtype.Text, txtEEmpCode.Text, TxtUserName.Text, "", "", "", "", "", "");
                    break;

                case "Role":
                    SW.SWComSearch("UserRights", "ROLE", "Role", Cmbtype.Text, txtEEmpCode.Text, TxtUserName.Text, "", "", "", "", "", "");
                    break;
            }

        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmpCode.Text = FrmViewNew.listvar;
                    TxtEmpName.Text = FrmViewNew.ListSubVar;
                    JcNo();
                   
           
                    break;
                case "EUserName":
                    TxtEUserName.Text = FrmViewNew.listvar;
                   
                    break;
                case "EEmployee":
                    txtEEmpCode.Text = FrmViewNew.listvar;
                    TxtEEmployeeName.Text = FrmViewNew.ListSubVar;
                    break;
                case "EDepartment":
                    txtEDeptcode.Text = FrmViewNew.listvar;
                    TxtEDepart.Text = FrmViewNew.ListSubVar;
                    break;
                case "Role":
                    TxtRoleDes.Text = FrmViewNew.ListSubVar;
                    TxtRoleNo.Text =FrmViewNew.listvar; 
                    break;
            }

        }
        private void CmbDept()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectUserRights("", "", "CmbDept","","");
            CmbDepartment.Items.Clear();
            CmbDepartment.Items.Add("SELECT");
            if (dt45.Rows.Count > 0)
            {
                CmbDepartment.Items.Clear();
                CmbDepartment.Items.Add("SELECT");
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbDepartment.Items.Add(dt45.Rows[i]["DepartmentName"].ToString());
                }
                CmbDepartment.SelectedIndex = 0;
            }
        }

        private void TxtEmpName_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbUser.Text != "Guest")
                {
                    if (CmbUser.Text != "SELECT")
                    {
                        if (CmbDepartment.Text != "SELECT")
                        {

                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            MessageBox.Show("Select the Department", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            CmbDepartment.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select the User Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        CmbUser.Focus();
                    }
                }
            }
        }

        private void TxtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbUser.Text != "Guest")
                {
                    if (CmbUser.Text != "SELECT")
                    {
                        if (CmbDepartment.Text != "SELECT")
                        {

                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("Employee");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }

                        }
                        else
                        {
                            MessageBox.Show("Select the Department", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            CmbDepartment.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select the User Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        CmbUser.Focus();
                    }
                }
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtEmpName_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbUser.Text != "Guest")
                {
                    if (CmbUser.Text != "SELECT")
                    {
                        if (CmbDepartment.Text != "SELECT")
                        {

                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Employee");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                                FrmV.ShowDialog(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                        }
                        else
                        {
                            MessageBox.Show("Select the Department", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            CmbDepartment.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select the User Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        CmbUser.Focus();
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
        
        }

        private void TxtEmpName_Enter(object sender, EventArgs e)
        {
            if (CmbUser.Text != "Guest" && BtnSubmit.Text!="&Update")
            {
                ld.Visible = true;
            }
        }

        private void TxtEmpName_Leave(object sender, EventArgs e)
        {
            if (CmbUser.Text != "Guest")
            {
                ld.Visible = false;
            }
        }

        private void CmbDepartment_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbDepartment.Text != "SELECT")
            {
                TxtDept.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName" ,CmbDepartment.Text);
            }

            
        }

        private void TxtCreate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (TxtUserName.Text != "")
            //    {
            //        System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
            //        if (TxtCreate.Text.Length > 0)
            //        {
            //            if (_Password.IsMatch(TxtCreate.Text))
            //            {

            //            }
            //            else
            //            {
            //                MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
            //                TxtCreate.Clear();
            //                e.Handled = true;
            //            }
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Enter User Name", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //        e.Handled = true;
            //        TxtUserName.Focus();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtConfirm_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (TxtUserName.Text != "")
            //    {
            //        System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
            //        if (TxtConfirm.Text.Length > 0)
            //        {
            //            if (_Password.IsMatch(TxtConfirm.Text))
            //            {

            //            }
            //            else
            //            {
            //                MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
            //                TxtConfirm.Clear();
            //                e.Handled = true;
            //            }
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Enter User Name", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //        e.Handled = true;
            //        TxtUserName.Focus();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtConfirm_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtConfirm_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCreate.Text != "")
                {
                    String NewPassWord = "", OldPassword = "";
                    OldPassword = TxtConfirm.Text;
                    NewPassWord = TxtCreate.Text;
                    if (NewPassWord == OldPassword)
                    {
                    }
                    else
                    {
                        MessageBox.Show("Password Are Mismatch", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        TxtConfirm.Clear();
                        TxtCreate.Clear();
                        TxtConfirm.Focus();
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbUser.Text != "SELECT")
                {
                   
                    if (BtnSubmit.Text == "&Submit")
                    {
                        StrAction = "Save";
                    }
                    else
                    {
                        StrAction = "Update";
                    }
                    if (TxtUserName.Text.ToUpper() == "SWOT")
                    {
                        MessageBox.Show("Not Created SWOT user Name");
                        return;
                    }
                    if (SW.ValidateForm(this))
                    {
                       // string LGCNT = BR.Decrypt(SW.SWGetTblFld("Log_Count", "Tbl_LoginCountLimit", "CompanyName", SW.strCompanyName, "", "", "", ""), "SWOT@123TECHTEAM");
                       // int M_LGCNT = Int32.Parse(LGCNT) + 1;
                       // string L_LGCNT = BR.Decrypt(SW.SWGetTblFld("Login_Limit", "Tbl_LoginCountLimit", "CompanyName", SW.strCompanyName, "", "", "", ""), "SWOT@123TECHTEAM");
                       // int M_L_LGCNT = Int32.Parse(L_LGCNT);

                       // if ((M_LGCNT) > (M_L_LGCNT))
                       // {
                       //     MessageBox.Show("Tool has reached its limit for User Creation, Contact Swot Technologies to enable new user creation.", SW.strCompanyName);

                       // }
                       // else
                       // {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                       // }
                    }
                }
               
                

                else
                {
                    MessageBox.Show("Select The User Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    CmbUser.Focus();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Admin", "User Creation");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                CmbUser.SelectedIndex = 0;
                CmbDepartment.Enabled = true;
                CmbUser.Enabled = true;
                CmbDepartment.SelectedIndex = 0;
                ListBox1.Items.Clear();
                ListBox2.Items.Clear();
                TxtUserName.Enabled = true;


            }
        }
        private void FillGrid()
        {
            FlexUserRights.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectUserRights("", "","FillGrid","","");

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    
                        FlexUserRights.Rows.Add();
                        
                       
                            FlexUserRights[i + 1, 1] = dt.Rows[i]["UserType"].ToString();
                            FlexUserRights[i + 1, 2] = dt.Rows[i]["UserName"].ToString();

                            FlexUserRights[i + 1, 3] = dt.Rows[i]["Role"].ToString();
                            FlexUserRights[i + 1, 4] = SW.SWGet_Name("RoleName", "UserRoleMasterHd", "RoleCode", FlexUserRights[i + 1, 3].ToString());
                        }
                    }
                 
               
                SW.SWRowHeaderNocomp(FlexUserRights);
            }
     

        private void TblUserRights_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblUserRights.SelectedTab.Text == "Edit")
            {
                   FlexUserRights.Rows.Count = 1;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWCntrlsClear(this);
                    CmbUser.Text = "Select";
                    CmbDepartment.Text = "Select";
                    ListBox1.Items.Clear();
                    ListBox2.Items.Clear();
                    StrAction = "Save";
                    FillGrid();
                    Cmbtype.SelectedIndex = 0;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        TxtUserName.Enabled = true;
                    }
                    else
                    {
                        TxtUserName.Enabled = false;
                    }

                    Watermark();
                    SW.SWRowHeaderNocomp(FlexUserRights);
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    // FlxGrdComplaint.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbDepartment.SelectedIndex = 0;
                    CmbUser.SelectedIndex = 0;
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtUserName.Enabled = true;
                }
                else
                {
                    TxtUserName.Enabled = false;
                }
                CmbUser.Enabled = true;
            }
         
        }

        private void FlexUserRights_MouseClick(object sender, MouseEventArgs e)
        {
            if (FlexUserRights.MouseRow > 0)
            {

                int CurrentRow = FlexUserRights.Row;
                if (Convert.ToString(FlexUserRights[CurrentRow, 1]) != "")
                {
                    if (FlexUserRights.ColSel == 5)
                    {
                        UserRights_Activated("", e);
                        SW.SetFunctionalrights("Admin", "User Creation");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(FlexUserRights[CurrentRow, 1]), Convert.ToString(FlexUserRights[CurrentRow, 2]),"SelectHD");
                        DisplayDtTable(Convert.ToString(FlexUserRights[CurrentRow, 1]), Convert.ToString(FlexUserRights[CurrentRow, 2]), "SelectDt");
                        TblUserRights.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        CmbDepartment.Enabled = false;
                        CmbUser.Enabled = false;
                    }
                    else if (FlexUserRights.ColSel == 6)
                    {
                        SW.SetFunctionalrights("Admin", "User Creation");
                        if (MdlAuto.StrDelete == "0" || MdlAuto.StrUserName == Convert.ToString(FlexUserRights[FlexUserRights.RowSel,2]))
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                UserRights_Activated("", e);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectUserRights(Convert.ToString(FlexUserRights[CurrentRow, 1]),Convert.ToString(FlexUserRights[CurrentRow, 2]),"Delete","","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                 
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        }

                    
                }
            }

        }

        public void DisplayHeaderTable(String UserType, String UserName, String Type)
        {
              DataTable dt = new DataTable();
            dt = BL.SelectUserRights(UserType,UserName,"SelectHD","","");
            if (dt.Rows.Count > 0)
            {

                CmbUser.Text = dt.Rows[0]["UserType"].ToString();
                CmbDept();
                TxtDept.Text = dt.Rows[0]["DepartmentCode"].ToString();
                CmbDepartment.Text = SW.SWGet_Name("DepartmentName","Tbl_DepartmentMaster","DepartmentCode",TxtDept.Text);
                TxtUserName.Text = dt.Rows[0]["UserName"].ToString();
                TxtEmpCode.Text = dt.Rows[0]["EmployeeCode"].ToString();
                TxtEmpName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpCode.Text);

                //if (String.IsNullOrEmpty(TxtEmpName.Text))TxtEmpName.Text = dt.Rows[0]["EmployeeCode"].ToString().Replace("G", "Guest");
                
                TxtRoleNo.Text=dt.Rows[0]["Role"].ToString();
                TxtRoleDes.Text = SW.SWGet_Name("RoleName", "UserRoleMasterHd", "RoleCode", TxtRoleNo.Text);

                if (dt.Rows[0]["Status"].ToString() == "Active")
                {
                    Inactive.Checked = false;
                }
                else
                {
                    Inactive.Checked = true;
                }

            }
        
        }
        public void DisplayDtTable(String UserType, String UserName, String Type)
        {
            DataTable DT = new DataTable();
            DataTable dts1 = new DataTable();
            DT = BL.SelectUserRights(UserType, UserName, "SelectDt", TxtEmpCode.Text, "");
            DataTable dts = new DataTable();
            dts = BL.SelectUserRights("", "", "JcNo", "", "");
            dts1 = BL.SelectUserRights("", UserName, "Location", TxtEmpCode.Text, "");

            //defaultLocation = dts.Rows[0]["LocationCode"].ToString();//--

            if (DT.Rows.Count > 0)
            {
               int row = DT.Rows.Count;
               if (row > 0)
               {
                   ListBox2.Items.Clear();
                   for (int i = 0; i < row; i++)
                   {

                       ListBox2.Items.Add(DT.Rows[i]["LocationCode"]);
                   }
               }


               defaultLocation = SW.SWGet_Name("WorkingLocation", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpCode.Text);

               for (int j = 0; j < dts1.Rows.Count; j++)
               {
                       ListBox1.Items.Add(dts1.Rows[j]["LocationCode"]);
               }
            }

        }

        private void UserRights_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete="1";
        }

        private void TxtEEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                Callsearch("EEmployee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Cmbtype.Focus();
            }
        }

        private void TxtEEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                //MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                e.Handled = true;
                Cmbtype.Focus();
            }
        }

        private void TxtEEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Cmbtype.Focus();
            }

        }

        private void TxtEEmployeeName_Enter(object sender, EventArgs e)
        {
            if (TxtEEmployeeName.Text == "Press F1 For Choose")
            {
                TxtEEmployeeName.Text = "";
                TxtEEmployeeName.ForeColor = Color.Black;
            }
        }

        private void TxtEEmployeeName_Leave(object sender, EventArgs e)
        {
            if (TxtEEmployeeName.Text.Length == 0)
            {
                TxtEEmployeeName.Text = "Press F1 For Choose";
                TxtEEmployeeName.ForeColor = Color.Gray;
            }
        }

        private void TxtEDepart_DoubleClick(object sender, EventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                Callsearch("EDepartment");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Cmbtype.Focus();
            }
        }

        private void TxtEDepart_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EDepartment");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                //MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                e.Handled = true;
                Cmbtype.Focus();
            }
        }

        private void TxtEDepart_KeyDown(object sender, KeyEventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EDepartment");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Cmbtype.Focus();
            }
        }

        private void TxtEDepart_Enter(object sender, EventArgs e)
        {
            if (TxtEDepart.Text == "Press F1 For Choose")
            {
                TxtEDepart.Text = "";
                TxtEDepart.ForeColor = Color.Black;
            }
        }

        private void TxtEDepart_Leave(object sender, EventArgs e)
        {
            if (TxtEDepart.Text.Length == 0)
            {
                TxtEDepart.Text = "Press F1 For Choose";
                TxtEDepart.ForeColor = Color.Gray;
            }
        }

        private void TxtEUserName_KeyDown(object sender, KeyEventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EUserName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Cmbtype.Focus();
            }
        }

        private void TxtEUserName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EUserName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                //MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                e.Handled = true;
                Cmbtype.Focus();
            }
        }

        private void TxtEUserName_DoubleClick(object sender, EventArgs e)
        {
            if (Cmbtype.Text != "SELECT")
            {
                Callsearch("EUserName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Select the User Type ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Cmbtype.Focus();
            }
        }

        private void TxtEUserName_Enter(object sender, EventArgs e)
        {
            if (TxtEUserName.Text == "Press F1 For Choose")
            {
                TxtEUserName.Text = "";
                TxtEUserName.ForeColor = Color.Black;
            }
        }

        private void TxtEUserName_Leave(object sender, EventArgs e)
        {
            if (TxtEUserName.Text.Length == 0)
            {
                TxtEUserName.Text = "Press F1 For Choose";
                TxtEUserName.ForeColor = Color.Gray;
            }
        }
        private void Watermark()
        {
            TxtEUserName.ForeColor = Color.Gray;
            TxtEUserName.Text = "Press F1 For Choose";
            this.TxtEUserName.Leave += new System.EventHandler(this.TxtEUserName_Leave);
            this.TxtEUserName.Enter += new System.EventHandler(this.TxtEUserName_Enter);
            TxtEDepart.ForeColor = Color.Gray;
            TxtEDepart.Text = "Press F1 For Choose";
            this.TxtEDepart.Leave += new System.EventHandler(this.TxtEDepart_Leave);
            this.TxtEDepart.Enter += new System.EventHandler(this.TxtEDepart_Enter);
            TxtEEmployeeName.ForeColor = Color.Gray;
            TxtEEmployeeName.Text = "Press F1 For Choose";
            this.TxtEEmployeeName.Leave += new System.EventHandler(this.TxtEEmployeeName_Leave);
            this.TxtEEmployeeName.Enter += new System.EventHandler(this.TxtEEmployeeName_Enter);
          
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            //if (Cmbtype.Text == "SELECT")
            //{
                
            //}
            Emp();
            SFill();
            Emp1();
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            txtEEmpCode.Clear();
            txtEDeptcode.Clear();
            Cmbtype.SelectedIndex = 0;
            Watermark();
            FillGrid();

            Cmbtype.Focus();
        }
        private void Emp()
        {
            if (TxtEUserName.Text == "Press F1 For Choose")
            {
                TxtEUserName.Text = "";
            }
           

        }

        private void Emp1()
        {
            if (TxtEUserName.Text == "")
            {
                TxtEUserName.ForeColor = Color.Gray;
                TxtEUserName.Text = "Press F1 For Choose";
                this.TxtEUserName.Leave += new System.EventHandler(this.TxtEUserName_Leave);
                this.TxtEUserName.Enter += new System.EventHandler(this.TxtEUserName_Enter);

            }
           


        }
        private void SFill()
        {
            FlexUserRights.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectUserRights(Cmbtype.Text, TxtEUserName.Text, "Get", txtEEmpCode.Text, txtEDeptcode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlexUserRights.Rows.Add();

                    FlexUserRights[i + 1, 1] = dt.Rows[i]["UserType"].ToString();
                    FlexUserRights[i + 1, 2] = dt.Rows[i]["UserName"].ToString();
                    FlexUserRights[i + 1, 3] = dt.Rows[i]["Role"].ToString();
                    FlexUserRights[i + 1, 4] = SW.SWGet_Name("RoleName", "UserRoleMasterHd", "RoleCode", FlexUserRights[i + 1, 3].ToString());
                 
                }
                SW.SWRowHeaderNocomp(FlexUserRights);
            }
        }

        private void TxtRoleDes_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Role");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
            FrmV.ShowDialog(this);
        }

        private void CmbUser_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbUser.Text == "Guest")
                {
                    TxtDept.Clear();
                    TxtEmpCode.Clear();
                    TxtEmpName.Clear();
                    CmbDepartment.Text = "";
                    CmbDepartment.Tag = "";
                    CmbDepartment.SelectedIndex = 0;
                    CmbDepartment.Enabled = false;
                    l2.Visible = false;
                    l3.Visible = false;
                   
                    int a = 0;

                    dt = BL.SelectUserRights("", "", "Guest", "", "");
                   if (dt.Rows.Count > 0)
                   {
                       for (int i = 0; i < dt.Rows.Count; i++)
                       {
                           a = Convert.ToInt16(dt.Rows[i]["GuestCount"].ToString());
                       }
                   }


                    TxtEmpCode.Text = "G" + (a + 1).ToString();
                    TxtEmpName.Text = "Guest" + (a + 1).ToString();
                    TxtEmpName.Tag = "";
                    TxtEmpName.ReadOnly = true;
                    TxtEmpName.Enabled = false;
                    JcNo1();
                }
                else
                {
                    TxtDept.Clear();
                    TxtEmpCode.Clear();
                    TxtEmpName.Clear();
                    CmbDepartment.Text = "";
                    CmbDepartment.Tag = "S Department";
                    CmbDepartment.Enabled = true;
                    TxtEmpName.Tag = "S Employee";
                    TxtEmpName.Enabled = true;
                    l2.Visible = true;
                    l3.Visible = true;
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

        private void Cmbtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbtype.Text == "Guest")
            {
                TxtEEmployeeName.Visible=false;
                TxtEDepart.Visible=false;
                label9.Visible = false;
                label10.Visible = false;
                
            }
            else
            {
                TxtEEmployeeName.Visible = true;
                TxtEDepart.Visible = true;
                label9.Visible = true;
                label10.Visible = true;
            }

            //TxtEUserName.Text = "Press F1 For Choose";
            //TxtEUserName.ForeColor = Color.Gray;
            //TxtEEmployeeName.Text = "Press F1 For Choose";
            //TxtEEmployeeName.ForeColor = Color.Gray;
            //TxtEDepart.Text = "Press F1 For Choose";
            //TxtEDepart.ForeColor = Color.Gray;
        }

        private void TxtRoleDes_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Role");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtRoleDes_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Role");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRights");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtRoleDes_Enter(object sender, EventArgs e)
        {
            lr.Visible = true;
        }

        private void TxtRoleDes_Leave(object sender, EventArgs e)
        {
            lr.Visible = false;
        }

        private void c1FlexGrid1_Click(object sender, EventArgs e)
        {

        }

        private void JcNo1()
        {
            try
            {
                DataTable dts = new DataTable();
                dts = BL.SelectLocation("", "FillGrid");
                if (dts.Rows.Count > 0)
                {
                    ListBox1.Items.Clear();
                    for (int i = 0; i < dts.Rows.Count; i++)
                    {
                        ListBox1.Items.Add(dts.Rows[i]["LocationCode"].ToString());
                       // string s;
                      //  s = SW.SWGet_Name("WorkingLocation", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpCode.Text);
                        //string sss = Convert.ToString(dts.Rows[i]["LocationCode"].ToString());
                            //ListBox1.Items.Remove(dts.Rows[i]["LocationCode"]);
                            //ListBox2.Items.Clear();
                            //ListBox2.Items.Add(dts.Rows[i]["LocationCode"]);
                            //defaultLocation = dts.Rows[i]["LocationCode"].ToString();
                        
                    }

                }

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void JcNo()
        {
            try
            {
                DataTable dts = new DataTable();
                dts = BL.SelectUserRights("", "", "JcNo", "", "");
                if (dts.Rows.Count > 0)
                {
                    ListBox1.Items.Clear();
                    for (int i = 0; i < dts.Rows.Count; i++)
                    {
                        ListBox1.Items.Add(dts.Rows[i]["LocationCode"].ToString());
                        string s;
                        s = SW.SWGet_Name("WorkingLocation", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpCode.Text);
                        string sss = Convert.ToString(dts.Rows[i]["LocationCode"].ToString());
                        if (s == sss)
                        {
                            ListBox1.Items.Remove(dts.Rows[i]["LocationCode"]);
                            ListBox2.Items.Clear();
                            ListBox2.Items.Add(dts.Rows[i]["LocationCode"]);
                            defaultLocation = dts.Rows[i]["LocationCode"].ToString();
                        }
                        }

                        }

                    }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (ListBox1.Items.Count == 0) return;
            try
            {
                if (ListBox1.Items.Count > 0)
                {
                    ListBox2.Items.Add(ListBox1.SelectedItem.ToString());
                    ListBox1.Items.Remove(ListBox1.SelectedItem);
                }               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
                      
            if (ListBox1.Items.Count > 0)
            ListBox1.SelectedIndex = 0;
            ListBox2.SelectedIndex = ListBox2.Items.Count - 1;
          
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (ListBox2.Items.Count == 0) return;
            try
            {
                if (ListBox2.SelectedItem!=null && !String.IsNullOrEmpty(ListBox2.SelectedItem.ToString()))
                {
                    ListBox1.Items.Add(ListBox2.SelectedItem.ToString());
                    ListBox2.Items.Remove(ListBox2.SelectedItem);
                }
                //if (ListBox2.Items.Count > 0)
                //{
                //    ListBox1.Items.Add(ListBox2.SelectedItem.ToString());
                //    ListBox2.Items.Remove(ListBox2.SelectedItem);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            if (ListBox2.Items.Count > 1)
                ListBox2.SelectedIndex = 1;
            ListBox1.SelectedIndex = ListBox1.Items.Count - 1;
            
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            if (ListBox1.Items.Count == 0) return;
            try
            {
                ListBox2.Items.AddRange(ListBox1.Items);
                ListBox1.Items.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            ListBox2.SelectedIndex = 0;
            
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (ListBox2.Items.Count == 0) return;
            try
            {
                ListBox1.Items.AddRange(ListBox2.Items);
                ListBox2.Items.Clear();
                if (CmbUser.Text != "Guest")
                {
                    ListBox1.Items.Remove(defaultLocation);
                    ListBox2.Items.Add(defaultLocation);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

            ListBox1.SelectedIndex = 0;
            
        }

        private void TxtUserName_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                if (e.Handled = (e.KeyChar == (char)Keys.Space))
                {
                    MessageBox.Show("Space are not allowed");
                }
               
           
       }

        private void TxtUserName_Leave(object sender, EventArgs e)
        {
            if (TxtUserName.Text.Length > 0)
            {
                if (SW.ChkRepeatData("Tbl_LoginDetails", "UserName", TxtUserName.Text) == false)
                {
                    TxtUserName.Clear();
                    TxtUserName.Focus();
                }
            }
        }

        private void ListBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (ListBox2.SelectedIndex == 0) ListBox2.SelectedIndex = -1;
            if (ListBox2.SelectedItem != null && ListBox2.SelectedItem.ToString() == defaultLocation) ListBox2.SelectedIndex = -1;
        }

        private void ListBox2_SelectedValueChanged(object sender, EventArgs e)
        {
            //if (ListBox2.SelectedIndex == 0) ListBox2.SelectedIndex = -1;
            if (ListBox2.SelectedItem!=null && ListBox2.SelectedItem.ToString() == defaultLocation) ListBox2.SelectedIndex = -1;
        }

        private void TxtUserName_Validating(object sender, CancelEventArgs e)
        {
            //System.Text.RegularExpressions.Regex regexAtLeastOneAlpha = new System.Text.RegularExpressions.Regex("[a-zA-Z]+");
            if (!String.IsNullOrEmpty(TxtUserName.Text))
            {
                if(!Char.IsLetter(TxtUserName.Text[0]))
                {
                MessageBox.Show("Username Should Begin With An Alphabet", SW.strCompanyName);
                TxtUserName.Clear();
                TxtUserName.Focus();
                }
            }
        }

        private void UserRights_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Admin", "User Creation");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void ListBox1_Validated(object sender, EventArgs e)
        {

        }

        private void TxtCreate_Validated(object sender, EventArgs e)
        {

        }

        private void CMDLimitActivation_Click(object sender, EventArgs e)
        {
            if (!String.IsNullOrEmpty(TXTACTIVATIONCODE.Text))
            {
                string ELT = BR.Decrypt (TXTACTIVATIONCODE.Text,"SWOT@123TECHTEAM");
                int E_LT = Int32.Parse(ELT);
                if (E_LT > 0)
                {
                    BL.SetLoginLimit(TXTACTIVATIONCODE.Text);

                    MessageBox.Show("Activation Accepted!", SW.strCompanyName);
                    TXTACTIVATIONCODE.Clear();
                    TXTACTIVATIONCODE.Focus();
                }
            }
            else
            {
                MessageBox.Show("Activation code cannot be empty!", SW.strCompanyName);
                TXTACTIVATIONCODE.Clear();
                TXTACTIVATIONCODE.Focus();
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TXTOUT.Text =BR.Encrypt(TXTINP.Text, "SWOT@123TECHTEAM");  
        }

        private void button2_Click(object sender, EventArgs e)
        {
            TXTOUT.Text = BR.Decrypt(TXTINP.Text, "SWOT@123TECHTEAM");  
        }

    }
}
