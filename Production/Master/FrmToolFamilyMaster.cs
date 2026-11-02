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
    public partial class FrmToolFamilyMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, TmpInc;
       int IncNo;
        DataTable dt = new DataTable();
        public FrmToolFamilyMaster()
        {
            InitializeComponent();
        }

        private void FrmToolFamilyMaster_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Employee Type", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Employee Type", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmToolFamilyMaster_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Tool Maintenance", "Tool Family");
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

        private void FrmToolFamilyMaster_KeyPress(object sender, KeyPressEventArgs e)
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
        private void FillGrid()
        {
            GrdEmpType.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.TypeToolMasterSelect("", "EditFill");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdEmpType.Rows.Add();
                    GrdEmpType.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["FamilyCode"].ToString();
                    GrdEmpType.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["FamilyName"].ToString();
                }
            }
        }
        private void AutoGradeCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {

                string TmpStr;
                DataTable Dt1 = new DataTable();
                Dt1 = BL.TypeToolMasterSelect("", "MaxEmpType");
                if (Dt1.Rows.Count > 0)
                {
                    TmpStr = Dt1.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String DepCode = TmpInc;
                        TxtFamilyCode.Text = DepCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String DepCode = TmpInc.ToString();
                        TxtFamilyCode.Text = DepCode.ToString();
                    }
                }
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                IncNo = SW.SWGetMaxCode("Tbl_ToolFamilyMaster", "IncNo", "FamilyCode", "", "", TxtFamilyCode.Text);
                TxtFamilyCode.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
        
            }
        }
    
        private void InsertGrade(String Type)
        {
            if (Type == "Insert")
            {
               // AutoGradeCode();
            }
            dt.Rows.Clear();

            dt = BL.ToolFamilyMaster(TxtFamilyCode.Text, TxtFamilyName.Text, IncNo, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "Tool Family");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                //DataTable DtSelect = new DataTable();
                //DtSelect = BL.TypeMasterSelect("", "EmpTypeAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtFamilyName, DtSelect);
                //*****//
                FillGrid();
                CodeGen();
                TxtFamilyCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "FamilyCode":
                    SW.SWComSearch("select distinct FamilyCode,FamilyName from Tbl_ToolFamilyMaster ", "FamilyCode", "FamilyCode", "FamilyName", this, "", "Family Code", "Family Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "FamilyCode":
                    TxtSFamilyCode.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertGrade(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertGrade(StrFlagtype);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    if (SW.ChkRepeatData("Tbl_ToolFamilyMaster", "FamilyName", TxtFamilyName.Text) == false)
                    {
                        StrAction = "Save";                       
                        return;
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtFamilyCode.Text == "")
                {
                    MessageBox.Show("Family Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtFamilyCode.Focus();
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
                    SW.SetFunctionalrights("Tool Maintenance", "Tool Family");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                   // AutoGradeCode();
                    TxtFamilyCode.Focus();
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

        private void GrdEmpType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEmpType.CurrentCell.ColumnIndex == 2)
                    {
                        //FrmEmployeeType_Activated("", e);
                        SW.SetFunctionalrights("Tool Maintenance", "Tool Family");
                        StrAction = "Update";
                        TxtFamilyCode.Text = Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value);
                        TxtFamilyName.Text = Convert.ToString(GrdEmpType.CurrentRow.Cells[1].Value);
                        TmpInc = SW.SWGet_Name("IncNo", "Tbl_EmployeeType", "TypeCode", TxtFamilyCode.Text);
                        TxtFamilyName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEmpType.CurrentCell.ColumnIndex == 3)
                    {
                       // FrmEmployeeType_Activated("", e);
                        SW.SetFunctionalrights("Tool Maintenance", "Tool Family");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This EmployeeType", "Tbl_EmployeeMaster", "EmployeeType", Convert.ToString(GrdEmpType.CurrentRow.Cells[1].Value), "", "", "Employee Master"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.TypeToolMasterDelete(Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value), "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    //***Auto Complete
                                    //DataTable DtSelect = new DataTable();
                                    //DtSelect = BL.TypeMasterSelect("", "EmpTypeAutoComplete");
                                    //SW.SWSetAutoCompleteTextBox(TxtFamilyName, DtSelect);
                                    //*****//
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                SW.SWCntrlsClear(this);
                                SW.SWFormButtonStatus(this, "Save");
                                CodeGen();
                                FillGrid();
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

        private void FrmToolFamilyMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Tool Family");
            SW.SWGridColor(GrdEmpType);
            SW.SWRowHeaderNo(GrdEmpType);
            CodeGen();
            FillGrid();
        }

        private void GrdEmpType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEmpType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSFamilyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FamilyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolFamilyMaster");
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

        private void TxtSFamilyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FamilyCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolFamilyMaster");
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

        private void TxtSFamilyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FamilyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolFamilyMaster");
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

        private void TxtSFamilyCode_TextChanged(object sender, EventArgs e)
        {
            GrdEmpType.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.TypeToolMasterSelect(TxtSFamilyCode.Text, "TechChanged");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdEmpType.Rows.Add();
                    GrdEmpType.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["FamilyCode"].ToString();
                    GrdEmpType.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["FamilyName"].ToString();
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSFamilyCode.Clear();
            FillGrid();
            
        }

        private void TxtSFamilyCode_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSFamilyCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }
    }
}
