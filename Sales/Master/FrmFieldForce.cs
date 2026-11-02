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
    public partial class FrmFieldForce : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;        
        DataTable dt = new DataTable();      
  
      //  SqlConnection con;
      //  SqlCommand cmd;

        public FrmFieldForce()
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

        private void AutoCode()
        {
            if (StrAction == "Save")
            {
                if (CmbType.Text != "")
                {
                    string TmpStr;
                    DataTable Dt = BL.FieldForceSelect("MaxIncNo", "", CmbType.Text);
                    for (int i = 0; Dt.Rows.Count > i;i++ )
                    {
                        String OperationCode = "";
                        TmpStr = Dt.Rows[i]["IncNo"].ToString();
                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                        {
                            TmpInc = "001";
                            if (CmbType.SelectedItem.ToString() == "ASM")
                            {
                                OperationCode = "ASM" + TmpInc;
                            }
                            if (CmbType.SelectedItem.ToString() == "ASE")
                            {
                                OperationCode = "ASE" + TmpInc;
                            }
                            if (CmbType.SelectedItem.ToString() == "ABM")
                            {
                                OperationCode = "ABM" + TmpInc;
                            }
                            TxtCode.Text = OperationCode.ToString();
                        }
                        else
                        {
                            TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                            if (CmbType.SelectedItem.ToString() == "ASM")
                            {
                                OperationCode = "ASM" + TmpInc.ToString();
                            }
                            if (CmbType.SelectedItem.ToString() == "ASE")
                            {
                                OperationCode = "ASE" + TmpInc.ToString();
                            }
                            if (CmbType.SelectedItem.ToString() == "ABM")
                            {
                                OperationCode = "ABM" + TmpInc.ToString();
                            }
                            TxtCode.Text = OperationCode.ToString();
                        }
                    }
                }
            }
        }

      
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Employee":
                    SW.SWComSearch("select Distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "FieldForce":
                    SW.SWComSearch("Select DISTINCT Type,Code,Name From Tbl_FieldForce", "FieldForce", "Type", "Code", this, "", "Type", "Code", "Asc", "Name", "Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmpCode.Text = FrmView.listvar;
                    TxtName.Text = FrmView.ListSubVar;
                    break;

                case "FieldForce":
                    TxtSCode.Text = FrmView.ListSubVar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertFieldForce(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertFieldForce(StrFlagtype);
            }
        }

        private void InsertFieldForce(String Type)
        {
            if (Type == "Insert")
            {
                AutoCode();
            }
            dt.Rows.Clear();
            int sNewName;
            if (ChkNewName.Checked == true)
            {
                sNewName = 1;
            }
            else
            {
                sNewName = 0;
            }
            String TblInc = TxtCode.Text.Substring(Convert.ToUInt16(CmbType.Text.ToString().Length));

            dt = BL.FieldForce(CmbType.Text,TxtCode.Text,TxtEmpCode.Text,TxtName.Text,TxtAddr.Text,TxtAddr1.Text,TxtCity.Text,txtStateName.Text,
                TxtCountry.Text, TxtPincode.Text, txtMobileNo.Text, TxtMail.Text, sNewName, TblInc, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Warehouse", "Field Force");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CmbType.SelectedIndex = -1;
                CmbType.Focus();
                CmbType.Enabled = true;
                ChkNewName.Enabled = true;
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
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtCode.Text == "")
                {
                    MessageBox.Show("Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCode.Focus();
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
                    SW.SetFunctionalrights("Warehouse", "Field Force");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    CmbType.SelectedIndex = -1;
                    CmbType.Enabled = true;
                    ChkNewName.Enabled = true;
                    CmbType.Focus();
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

     
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSCode.Clear();
                FillGrid();               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }          
        }

        private void FillGrid()
        {
            GrdFieldFource.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.FieldForceSelect("FillGrid","", "");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdFieldFource.Rows.Add();
                    GrdFieldFource.Rows[i].Cells[0].Value = selectDtData.Rows[i]["Type"].ToString();
                    GrdFieldFource.Rows[i].Cells[1].Value = selectDtData.Rows[i]["Code"].ToString();
                    GrdFieldFource.Rows[i].Cells[2].Value = selectDtData.Rows[i]["Name"].ToString();
                }
            }      
        }

    
        private void TxtCostCategoryCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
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

        private void TxtCostCategoryCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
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

        private void TxtCostCategoryCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_FieldForce", "Code", TxtCode.Text) == false)
                        {
                            TxtCode.Text = "";
                            TxtCode.Focus();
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

        private void TxtSCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FieldForce");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FieldForce");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FieldForce");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FieldForce");
                        FrmV.ShowDialog(this);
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

        private void TxtSCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FieldForce");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FieldForce");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSCode_Leave(object sender, EventArgs e)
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

        private void TxtSCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCode.Text != "")
                {
                    GrdFieldFource.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.FieldForceSelect("Select",TxtSCode.Text, "");
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdFieldFource.Rows.Add();
                            GrdFieldFource.Rows[i].Cells[0].Value = selectDtData.Rows[i]["Type"].ToString();
                            GrdFieldFource.Rows[i].Cells[1].Value = selectDtData.Rows[i]["Code"].ToString();
                            GrdFieldFource.Rows[i].Cells[2].Value = selectDtData.Rows[i]["Name"].ToString();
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

        private void FrmFieldForce_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Field Force Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                ////Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Field Force Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void FrmFieldForce_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Warehouse", "Field Force");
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

        private void FrmFieldForce_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmFieldForce_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdFieldFource);
                SW.SWRowHeaderNo(GrdFieldFource);
                SW.SetFunctionalrights("Warehouse", "Field Force");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CmbType.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFieldFource_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdFieldFource.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdFieldFource.CurrentCell.ColumnIndex == 3)
                    {
                       // FrmFieldForce_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "Field Force");
                        StrAction = "Update";
                        TxtCode.Text = Convert.ToString(GrdFieldFource.CurrentRow.Cells[1].Value);
                        DisplayHt(TxtCode.Text);
                        TbFieldForce.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbFieldForce.Focus();
                        CmbType.Enabled = false;
                        ChkNewName.Enabled = false;
                    }
                    else if (GrdFieldFource.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmFieldForce_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "Field Force");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.FieldForceSelect("Delete",Convert.ToString(GrdFieldFource.CurrentRow.Cells[1].Value), "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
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
        }

        private void DisplayHt(String Code)
        {
            try
            {
                DataTable DT = BL.FieldForceSelect("Select", Code, "");
                if (DT.Rows.Count > 0)
                {
                    CmbType.Text = DT.Rows[0]["Type"].ToString();
                    if (DT.Rows[0]["New"].ToString() == "1")
                    {
                       ChkNewName.Checked = true;
                    }
                    else
                    {
                        ChkNewName.Checked = false;
                    }
                    TxtEmpCode.Text = DT.Rows[0]["EmpCode"].ToString();
                    TxtName.Text = DT.Rows[0]["Name"].ToString();
                    TxtAddr.Text = DT.Rows[0]["Address1"].ToString();
                    TxtAddr1.Text = DT.Rows[0]["Address2"].ToString();
                    TxtCity.Text = DT.Rows[0]["City"].ToString();
                    txtStateName.Text = DT.Rows[0]["State"].ToString();
                    TxtCountry.Text = DT.Rows[0]["Country"].ToString();
                    TxtPincode.Text = DT.Rows[0]["PinCode"].ToString();
                    txtMobileNo.Text = DT.Rows[0]["MobileNo"].ToString();
                    TxtMail.Text = DT.Rows[0]["Emailid"].ToString();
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

        private void GrdFieldFource_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFieldFource);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFieldFource_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFieldFource);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            AutoCode();
        }

        private void CmbType_TextChanged(object sender, EventArgs e)
        {
            AutoCode();
        }

        private void TxtMail_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
                         @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
                         @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtMail.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtMail.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Enter Valid E-mail ID");
                        TxtMail.Clear();
                        TxtMail.Focus();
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

        private void txtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Allow Only [0-9-,/\\ ]", SW.strCompanyName);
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

        private void TxtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtPincode.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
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

        private void TxtName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (ChkNewName.Checked == false)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FieldForce");
                            FrmV.ShowDialog(this);
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
                else
                {
                    e.Handled = false;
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

        private void ChkNewName_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkNewName.Checked == true)
            {
                TxtName.ReadOnly = false;
                TxtName.Clear();
            }
            else
            {
                TxtName.ReadOnly = true;
                TxtName.Clear();
            }
        }

        private void TxtName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (ChkNewName.Checked == false)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Employee");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FieldForce");
                                FrmV.ShowDialog(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }
                        }
                    }
                    e.Handled = true;
                }
                else
                {
                    e.Handled = false;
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

        private void TxtName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (ChkNewName.Checked == false)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FieldForce");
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

        private void TxtName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (ChkNewName.Checked == false)
                    {
                        LblHelp1.Visible = true;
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

        private void TxtName_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TbFieldForce_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbFieldForce.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    CmbType.SelectedIndex = -1;
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        CmbType.SelectedIndex = -1;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CmbType.Enabled = true;
                        ChkNewName.Enabled = true;
                        AutoCode();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
