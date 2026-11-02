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
    public partial class FrmLeaveOpening : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;

        DataTable dt = new DataTable();

        public FrmLeaveOpening()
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

        private void CodeGen()
        {

            //IntIncNo = SW.SWGetMaxCode("Tbl_LeaveOpening", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            //TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;

        }

        private void FrmLeaveOpening_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLeaveOpening);
                SW.SWRowHeaderNo(GrdLeaveOpening);
                SW.SetFunctionalrights("HR", "Leave Opening");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdLeaveOpening.Text = "Months";
                CodeGen();
                FillGrid();
                CmbLeaveType.Focus();
                CheckTransfer();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLeaveOpening_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLeaveOpening_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Leave Opening");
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

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            if (Type == "Insert")
            {
                if (Type == "Insert")
                {
                    CodeGen();
                }

                dt = BL.LeaveOpening(TxtEntryNo.Text + '/' + TxtAccountYear.Text, TxtEntryDate.Text, TxtAccountYear.Text,
                    TxtEntryNo.Text, CmbLeaveType.Text, TxtLeaveDays.Text, TxtEmployeeCode1.Text,
                    MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type, CmbMonth.Text);
            }
            else
            {
                dt = BL.LeaveOpening(TxtEntryNo.Text, TxtEntryDate.Text, TxtAccountYear.Text,
                    TxtEntryNo.Text, CmbLeaveType.Text, TxtLeaveDays.Text, TxtEmployeeCode1.Text,
                    MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type, CmbMonth.Text);
            }

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbLeaveType.SelectedIndex = -1;
                CmbSLeaveType.SelectedIndex = -1;
                FillGrid();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWCntrlsClear(this);
                CmbLeaveType.Enabled = true;
                CodeGen();
                CmbMonth.SelectedIndex = -1;
                CmbLeaveType.Focus();
                CheckTransfer();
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
                if (CmbLeaveType.Text == "")
                {
                    MessageBox.Show("Leave Type not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbLeaveType.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            string Chk = SW.SWGet_NameThree("EmployeeCode", "Tbl_LeaveOpening", "EmployeeCode", TxtEmployeeCode.Text, "LeaveType", CmbLeaveType.Text, "year1", SW.SWDateNow().ToString("yyyy"));
                            if (Chk != "")
                            {
                                MessageBox.Show("This Employee already exist", SW.strCompanyName);
                                return;
                            }
                        }
                        if (SW.SWGridValidate(GrdLeaveOpening))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Leave Opening");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    CmbLeaveType.SelectedIndex = -1;
                    CmbSLeaveType.SelectedIndex = -1;
                    FillGrid();
                    StrAction = "Save";
                    CmbLeaveType.Enabled = true;
                    CmbMonth.SelectedIndex = -1;
                    CodeGen();
                    CmbLeaveType.Focus();
                    CheckTransfer();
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
                SW.SWCntrlsClear(this);
                CmbLeaveType.SelectedIndex = -1;
                CmbSLeaveType.SelectedIndex = -1;
                CmbLeaveType.Enabled = true;
                CmbLeaveType.Focus();
                SW.SWFormButtonStatus(this, "Save");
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
            GrdLeaveOpening.Rows.Clear();
            DataTable dtData = new DataTable();
            dtData = BL.DeleteLeaveOpening("", "SelectAll");
            for (int i = 0; i < dtData.Rows.Count; i++)
            {
                GrdLeaveOpening.Rows.Add();
                GrdLeaveOpening.Rows[i].Cells[0].Value = dtData.Rows[i]["EntryNo"].ToString();
                GrdLeaveOpening.Rows[i].Cells[1].Value = dtData.Rows[i]["LeaveType"].ToString();
                GrdLeaveOpening.Rows[i].Cells[2].Value = dtData.Rows[i]["LeaveDays"].ToString();
                //GrdLeaveOpening.Rows[i].Cells[3].Value = dtData.Rows[i]["EmployeeCode"].ToString();
                GrdLeaveOpening.Rows[i].Cells[3].Value = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dtData.Rows[i]["EmployeeCode"].ToString());
                GrdLeaveOpening.Rows[i].Cells[4].Value = dtData.Rows[i]["EmployeeName"].ToString();
            }
        }

        private void CmbSLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSLeaveType.Text != "")
                {
                    GrdLeaveOpening.Rows.Clear();
                    DataTable dtData = new DataTable();
                    dtData = BL.DeleteLeaveOpening(CmbSLeaveType.Text, "SelectLeaveType");
                    for (int i = 0; i < dtData.Rows.Count; i++)
                    {
                        GrdLeaveOpening.Rows.Add();
                        GrdLeaveOpening.Rows[i].Cells[0].Value = dtData.Rows[i]["EntryNo"].ToString();
                        GrdLeaveOpening.Rows[i].Cells[1].Value = dtData.Rows[i]["LeaveType"].ToString();
                        GrdLeaveOpening.Rows[i].Cells[2].Value = dtData.Rows[i]["LeaveDays"].ToString();
                        GrdLeaveOpening.Rows[i].Cells[3].Value = dtData.Rows[i]["EmployeeCode"].ToString();
                        GrdLeaveOpening.Rows[i].Cells[4].Value = dtData.Rows[i]["EmployeeName"].ToString();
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

        private void GrdLeaveOpening_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLeaveOpening.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdLeaveOpening.CurrentCell.ColumnIndex == 5)
                    {
                        //FrmLeaveOpening_Activated("", e); 
                        SW.SetFunctionalrights("HR", "Leave Opening");
                        StrAction = "Update";
                        //CmbLeaveType.Enabled = false;
                        DataTable dtData = new DataTable();
                        dtData = BL.DeleteLeaveOpening(Convert.ToString(GrdLeaveOpening.CurrentRow.Cells[0].Value), "Select");
                        if (dtData.Rows.Count > 0)
                        {
                            TxtEntryNo.Text = dtData.Rows[0]["EntryNo"].ToString();
                            CmbLeaveType.Text = dtData.Rows[0]["LeaveType"].ToString();
                            TxtLeaveDays.Text = dtData.Rows[0]["LeaveDays"].ToString();
                            CmbMonth.Text = dtData.Rows[0]["PMonth"].ToString();
                            //TxtEmployeeCode.Text = dtData.Rows[0]["EmployeeCode"].ToString();
                            TxtEmployeeCode.Text = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dtData.Rows[0]["EmployeeCode"].ToString());
                            TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dtData.Rows[0]["EmployeeCode"].ToString());
                            TxtEmployeeCode1.Text = dtData.Rows[0]["EmployeeCode"].ToString();
                        }
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdLeaveOpening.CurrentCell.ColumnIndex == 6)
                    {
                        //   FrmLeaveOpening_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Opening");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteLeaveOpening(Convert.ToString(GrdLeaveOpening.CurrentRow.Cells[0].Value), "Delete");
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
                            //CmbLeaveType.SelectedIndex = -1;
                            //CmbSLeaveType.SelectedIndex = -1;
                            //CmbLeaveType.Enabled = true;
                            //CmbLeaveType.Focus();
                            //SW.SWFormButtonStatus(this, "Save");
                            //CodeGen();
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

        private void GrdLeaveOpening_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveOpening);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLeaveOpening_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveOpening);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLeaveDays_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtLeaveDays.Text, e);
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
            switch (_strOpt)
            {
                case "Employee":
                    //SW.SWComSearch("Select EmployeeCode,EmployeeName From Tbl_EmployeeMaster", "Employee", "EmployeeCode", "Employeename", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("Select SwapCardNo,EmployeeName,EmployeeCode From Tbl_EmployeeMaster", "Employee", "SwapCardNo", "Employeename", this, "", "Employee Code", "Employee Name", "Asc", "EmployeeCode", "EmpId", "", "", "", "", "", "", "", "", "", 0, "");
                 
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    TxtEmployeeCode1.Text = FrmView.ListSubVar1;
                   // TxtEmployeeCode1.Text = SW.SWGet_NameTwo("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text, "EmployeeName", TxtEmployeeName.Text);
                    BtnSubmit.Focus();
                    break;
            }
        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveOpening");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    LblHelp1.Visible = true;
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

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveOpening");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveOpening");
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLeaveOpening_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Opening", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Opening", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbLeaveType_Enter(object sender, EventArgs e)
        {
            DataTable DT = BL.DeleteLeaveOpening(TxtEntryNo.Text, "LeaveType");
            if (DT.Rows.Count > 0)
            {
                CmbLeaveType.Items.Clear();
                for (int i = 0; i < DT.Rows.Count; i++)
                {

                    CmbLeaveType.Items.Add(DT.Rows[i]["LeaveType"].ToString());
                }
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.LeaveOpening(TxtEntryNo.Text + '/' + TxtAccountYear.Text, TxtEntryDate.Text, TxtAccountYear.Text,
                    TxtEntryNo.Text, CmbLeaveType.Text, TxtLeaveDays.Text, TxtEmployeeCode.Text,
                    MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), "Process", "JAN");
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbLeaveType.SelectedIndex = -1;
                CmbSLeaveType.SelectedIndex = -1;
                FillGrid();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWCntrlsClear(this);
                CmbLeaveType.Enabled = true;
                CodeGen();
                CmbLeaveType.Focus();
                CheckTransfer();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        public void CheckTransfer()
        {
            string Year, Found;
            Year = SW.SWDateNow().ToString("yyyy");
            Found = SW.SWGet_Name("year1", "Tbl_LeaveOpening", "year1", Year);
            if (Convert.ToString(Found) == "")
            {
                BtnProcess.Enabled = true;
            }
            else
            {
                BtnProcess.Enabled = false;
            }

        }

        private void TxtEmployeeCode_Validated(object sender, EventArgs e)
        {
            if (CmbLeaveType.Text != "" && TxtEmployeeCode.Text != "")
            {
                string Chk = SW.SWGet_NameThree("EmployeeCode", "Tbl_LeaveOpening", "EmployeeCode", TxtEmployeeCode1.Text, "LeaveType", CmbLeaveType.Text, "year1", SW.SWDateNow().ToString("yyyy"));
                if (Chk != "")
                {
                    TxtEmployeeCode.Text = "";
                    TxtEmployeeCode1.Clear();
                    TxtEmployeeName.Clear();

                    MessageBox.Show("This Employee already exist", SW.strCompanyName);
                }
            }
        }

        private void CmbSLeaveType_Enter(object sender, EventArgs e)
        {
            DataTable DT = BL.DeleteLeaveOpening(TxtEntryNo.Text, "LeaveType");
            if (DT.Rows.Count > 0)
            {
                CmbSLeaveType.Items.Clear();
                for (int i = 0; i < DT.Rows.Count; i++)
                {

                    CmbSLeaveType.Items.Add(DT.Rows[i]["LeaveType"].ToString());
                }
            }
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void CmbMonth_Validated(object sender, EventArgs e)
        {
            string Month= SW.SWGet_Name("PMonth", "Tbl_LeaveOpening", "year1", SW.SWDateNow().ToString("yyyy"));
            if (Month != CmbMonth.Text)
            {
                CmbMonth.Text = Month;
                MessageBox.Show("This Year Opening Month is :" + Month);
            }

        }

    }

}

