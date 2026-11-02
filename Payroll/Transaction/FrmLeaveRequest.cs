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
    public partial class FrmLeaveRequest : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        String Gender;
        int IntIncNo;
        bool ChkFlag = true;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmLeaveRequest()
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
            IntIncNo = SW.SWGetMaxCode("Tbl_LeaveRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtLeaveReqNo.Text ="LVE"+ Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtLeaveReqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
            Gender = SW.SWGet_Name("Gender", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        }

        private void FrmLeaveRequest_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLeaveRequest);
                SW.SWRowHeaderNo(GrdLeaveRequest);
                SW.SetFunctionalrights("HR", "Leave Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                if (Gender == "Male")
                {
                    CmbLeaveType.Items.Remove("Maternity Leave");
                }
                FillGrid();
                CmbLeaveType.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLeaveRequest_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    if (ChkFlag == true)
                    {
                        SW.SWFormKeyPress(this, e.KeyChar);
                    }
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

        private void FrmLeaveRequest_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Leave Request");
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
                InsertLeaveRequest(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLeaveRequest(StrFlagtype);
            }
        }

        private void InsertLeaveRequest(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_LeaveRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtLeaveReqNo.Text = "LVE" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            DataTable dt = new DataTable();

            String SpecialLeave = "0", AdvanceLeave = "0";
            if (ChkSpecialLeave.Checked == true)
            {
                SpecialLeave = "1";
            }
            else
            {
                SpecialLeave = "0";
            }
            if (ChkAdvanceLeave.Checked == true)
            {
                AdvanceLeave = "1";
            }
            else
            {
                AdvanceLeave = "0";
            }

            //dt = BL.LeaveRequest(TxtLeaveReqNo.Text + '/' + TxtAccountYear.Text, TxtLeaveReqDate.Text, TxtLeaveReqNo.Text.Substring(3, 4),
            //    TxtAccountYear.Text, TxtEmployeeCode.Text, CmbLeaveType.Text, TxtBalanceLeave.Text, TxtLeaveFrom.Text, TxtLeaveTo.Text,
            //    TxtSubject.Text, richTxtDescription.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), cmboptionalleave.Text,
            //    Type, TXtNoofDay.Text, CmbNoonType.Text, CmbNoonTypeTo.Text, SpecialLeave, AdvanceLeave);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Leave Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                CmbLeaveType.Focus();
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
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    cmboptionalleave.Tag = "D Leave Date";
                }
                else
                {
                    cmboptionalleave.Tag = "";
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (SW.ChkReverseData("This Request", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text+'/'+TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
                    SW.SetFunctionalrights("HR", "Leave Request");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CodeGen();
                    CmbLeaveType.Focus();
                    CmbLeaveType.SelectedIndex = -1;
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

        private void CmbLeaveType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbLeaveType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtLeaveFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLeaveFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtLeaveFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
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

        private void TxtLeaveFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtLeaveFrom.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtLeaveFrom.Text);
                        TxtLeaveFrom.Clear();
                        TxtLeaveFrom.Focus();
                    }
                    else
                    {
                        if (TxtLeaveTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Leave From", Convert.ToDateTime(TxtLeaveTo.Text), Convert.ToDateTime(TxtLeaveFrom.Text), "Leave To") == false)
                            {
                                TxtLeaveFrom.Text = "";
                                TxtLeaveFrom.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "")
                {
                    if (TxtLeaveTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Leave From", Convert.ToDateTime(TxtLeaveTo.Text), Convert.ToDateTime(TxtLeaveFrom.Text), "Leave To") == false)
                        {
                            TxtLeaveFrom.Text = "";
                            TxtLeaveFrom.Focus();
                        }
                    }
                }
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void TxtLeaveTo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS3, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLeaveTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtLeaveTo);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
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

        private void TxtLeaveTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtLeaveTo.Text);
                        TxtLeaveTo.Clear();
                        TxtLeaveTo.Focus();
                    }
                    else
                    {
                        if (TxtLeaveFrom.Text != "")
                        {
                            if (SW.EntryDtChk("Leave To", Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), "Leave From") == false)
                            {
                                TxtLeaveTo.Text = "";
                                TxtLeaveTo.Focus();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text != "")
                    {
                        if (SW.EntryDtChk("Leave To", Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), "Leave From") == false)
                        {
                            TxtLeaveTo.Text = "";
                            TxtLeaveTo.Focus();
                        }
                    }
                }
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text,CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LeaveRequest":
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "", Where = "Where";
                    if (TxtTo.Text == "" && CmbSLeaveType.Text == "")
                    {
                        StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate From Tbl_LeaveRequest Where AccountYear='"+MdlAuto .StrAccYear +"' and EmployeeCode='" + EmployeeCode + "'";
                    }
                    else if (TxtTo.Text == "" && CmbSLeaveType.Text != "")
                    {
                        StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate From Tbl_LeaveRequest Where AccountYear='" + MdlAuto.StrAccYear + "' and LeaveType='" + CmbSLeaveType.Text + "' and EmployeeCode='" + EmployeeCode + "'";
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text == "")
                    {
                        StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate From Tbl_LeaveRequest Where AccountYear='" + MdlAuto.StrAccYear + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'";
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text != "")
                    {
                        StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate From Tbl_LeaveRequest Where AccountYear='" + MdlAuto.StrAccYear + "' and LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'";
                    }
                    SW.SWComSearch(StrSql, "LeaveRequest", "LeaveRequestNo", "LeaveRequestDate", this, "" + Where + "", "Leave Request No", "Leave Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "LeaveRequest":
                    TxtSLeaveReuestNo.Text = FrmView.listvar;
                    break;
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            String StrSql = "";
                            con = SW.SwotConnection();
                            con.Open();
                            if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text == "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", "", "", "", "From1");
                            }
                            else if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text != "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and LeaveType='" + CmbSLeaveType.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, CmbSLeaveType.Text, "", "", "", "From2");
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text == "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest(TxtSLeaveReuestNo.Text, TxtFrom.Text, TxtTo.Text, EmployeeCode, "", "", "", "", "From3");
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text != "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and LeaveType='" + CmbSLeaveType.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest(TxtSLeaveReuestNo.Text, TxtFrom.Text, TxtTo.Text, EmployeeCode, CmbSLeaveType.Text, "", "", "", "From4");
                            }
                            cmd = new SqlCommand(StrSql, con);
                            GrdLeaveRequest.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdLeaveRequest.Rows.Add();
                                    GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLeaveRequest.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt ("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
                    LblSDate.Visible = true;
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            SW.SWDate(keyascii, TxtTo);
                            e.Handled = true;
                        }
                        else
                        {
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                    TxtFrom.Focus();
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtTo.Text);
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtFrom.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtTo.Text = "";
                                TxtTo.Focus();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtTo.Text.Length == 10)
                        {
                            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            String StrSql = "";
                            con = SW.SwotConnection();
                            con.Open();
                            if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text == "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", "", "", "", "To1");
                            }
                            else if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text != "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and LeaveType='" + CmbSLeaveType.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", "", CmbSLeaveType.Text, "", "To2"); 
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text == "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", TxtSLeaveReuestNo.Text, "", "", "To3"); 
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text != "")
                            {
                                //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and LeaveType='" + CmbSLeaveType.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestDate desc";
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "To4"); 
                            }
                            cmd = new SqlCommand(StrSql, con);
                            GrdLeaveRequest.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdLeaveRequest.Rows.Add();
                                    GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLeaveRequest.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void TxtSLeaveReuestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LeaveRequest");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequest");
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

        private void TxtSLeaveReuestNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text == "")
                    {
                        TxtTo.Text = "";
                    }
                }
                SW.VisibleF1Hlp(TxtSLeaveReuestNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLeaveReuestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LeaveRequest");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequest");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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

        private void TxtSLeaveReuestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LeaveRequest");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequest");
                    FrmV.ShowDialog(this);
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

        private void TxtSLeaveReuestNo_Leave(object sender, EventArgs e)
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

        private void TxtSLeaveReuestNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLeaveReuestNo.Text != "")
                {
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    if (TxtTo.Text == "" && CmbSLeaveType.Text == "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", "", "", EmployeeCode, "", TxtSLeaveReuestNo.Text, "", "", "LeaveReuestNo1");
                    }
                    else if (TxtTo.Text == "" && CmbSLeaveType.Text != "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and LeaveType='" + CmbSLeaveType.Text + "' and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", "", "", EmployeeCode, "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "LeaveReuestNo2");
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text == "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", TxtSLeaveReuestNo.Text, "", "", "LeaveReuestNo3");
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text != "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, EmployeeCode, "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "LeaveReuestNo4");
                    }
                    cmd = new SqlCommand(StrSql, con);
                    GrdLeaveRequest.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLeaveRequest.Rows.Add();
                            GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                            GrdLeaveRequest.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void CmbSLeaveType_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text == "")
                    {
                        TxtTo.Text = "";
                    }
                }
                String StrDepartmentName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbSLeaveType.Items.Clear();
                cmd = new SqlCommand("select distinct LeaveType from Tbl_LeaveRequest", con);
                TheReader = cmd.ExecuteReader();
                CmbSLeaveType.Items.Clear();
                while (TheReader.Read())
                {
                    StrDepartmentName = TheReader["LeaveType"].ToString();

                    if (StrDepartmentName != "" && StrDepartmentName != null)
                    {
                        CmbSLeaveType.Items.Add(StrDepartmentName);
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

        private void CmbSLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSLeaveType.Text != "")
                {
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    if (TxtTo.Text == "" && TxtSLeaveReuestNo.Text == "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveType='" + CmbSLeaveType.Text + "'  order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", "", "", "", "", "", CmbSLeaveType.Text, "", "CmbSLeaveType1");
                    }
                    else if (TxtTo.Text == "" && TxtSLeaveReuestNo.Text != "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", "", "", "", "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "CmbSLeaveType2");
                    }
                    else if (TxtTo.Text != "" && TxtSLeaveReuestNo.Text == "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", "", CmbSLeaveType.Text, "", "CmbSLeaveType3");
                    }
                    else if (TxtTo.Text != "" && TxtSLeaveReuestNo.Text != "")
                    {
                        //StrSql = "Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest Where LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestNo='" + TxtSLeaveReuestNo.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by LeaveRequestNo desc";
                        dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "CmbSLeaveType4");
                    }
                    cmd = new SqlCommand(StrSql, con);
                    GrdLeaveRequest.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLeaveRequest.Rows.Add();
                            GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                            GrdLeaveRequest.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                CmbSLeaveType.SelectedIndex = -1;
                CodeGen();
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

        private void GrdLeaveRequest_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdLeaveRequest.CurrentCell.ColumnIndex == 5)
                    {
                        FrmLeaveRequest_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Request");
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[0].Value), "Select");
                        TpLeaveRequest.SelectedTab = Add;
                        CmbLeaveType.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdLeaveRequest.CurrentCell.ColumnIndex == 6)
                    {
                        FrmLeaveRequest_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Request");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Request", "Tbl_LeaveRequestApproval", "LeaveRequestNo", Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[0].Value), "", "", "Approval") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectLeaveRequest(Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[0].Value),"","","","","","","", "Delete");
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
        }

        private void GrdLeaveRequest_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLeaveRequest_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpLeaveRequest_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpLeaveRequest.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);
                    //FillGrid();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        CodeGen();
                        StrAction = "Save";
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

        private void FillGrid()
        {
            //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            GrdLeaveRequest.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectLeaveRequest("","","","","","","","", "Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdLeaveRequest.Rows.Add();
                    GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                    GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                    GrdLeaveRequest.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                }
            }
        }

        public void DisplayHtTable(String LeaveRequestNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectLeaveRequest(LeaveRequestNo,"","","","","","","", Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["LeaveRequestNo"].ToString().Split('/');
                    TxtLeaveReqNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtLeaveReqDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName","Tbl_EmployeeMaster","EmployeeCode",SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    CmbLeaveType.Text = SelectDtData.Rows[i]["LeaveType"].ToString();
                    TxtBalanceLeave.Text = SelectDtData.Rows[i]["BalanceLeave"].ToString();
                    TxtLeaveFrom.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    TxtLeaveTo.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                    TxtSubject.Text = SelectDtData.Rows[i]["Subject"].ToString();
                    richTxtDescription.Text = SelectDtData.Rows[i]["Description"].ToString();
                    TXtNoofDay.Text = SelectDtData.Rows[i]["NoofDays"].ToString();
                    if (SelectDtData.Rows[i]["LeaveType"].ToString() == "Optional Leave")
                    {
                        cmboptionalleave.Visible = true;

                        cmboptionalleave.Text = Convert.ToDateTime(SelectDtData.Rows[i]["OptionalLeaveDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        cmboptionalleave.Visible = false;
                    }
                    CmbNoonType.Text = SelectDtData.Rows[i]["NoonType"].ToString();
                    CmbNoonTypeTo.Text = SelectDtData.Rows[i]["NoonTypeTo"].ToString();
                    if (SelectDtData.Rows[i]["SpecialLeave"].ToString() == "1")
                    {
                        ChkSpecialLeave.Checked = true;
                    }
                    else
                    {
                        ChkSpecialLeave.Checked = false;
                    }
                    if (SelectDtData.Rows[i]["AdvanceLeave"].ToString() == "1")
                    {
                        ChkAdvanceLeave.Checked = true;
                    }
                    else
                    {
                        ChkAdvanceLeave.Checked = false;
                    }
                }
            }
        }

        private void TxtSubject_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                ChkFlag = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void richTxtDescription_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                ChkFlag = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubject_Leave(object sender, EventArgs e)
        {
            try
            {
                ChkFlag = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void richTxtDescription_Leave(object sender, EventArgs e)
        {
            try
            {
                ChkFlag = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbLeaveType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                SqlDataAdapter daa = new SqlDataAdapter(qry1, con);
                con.Close();                
                TxtBalanceLeave.Text = "0";
                string format1 = "yyyy-MM-dd HH:mm:ss";
                string date1 = TxtLeaveReqDate.Text;
                DateTime a1 = Convert.ToDateTime(date1);
                string b1 = a1.ToString(format1);
                DataTable dt = new DataTable();
                cmboptionalleave.Visible = false;
                String LeaveType = "";
                if (CmbLeaveType.Text == "FN" || CmbLeaveType.Text == "AN")
                {
                    LeaveType = "Annual Leave";
                }
                else
                {
                    LeaveType = CmbLeaveType.Text;
                }
                con = SW.SwotConnection();
                con.Open();
                SqlDataAdapter da = new SqlDataAdapter("USPS_Leavedayscalculation '" + LeaveType + "','" + TxtEmployeeCode.Text + "','" + b1 + "','" + TxtAccountYear.Text + "'", con);
                da.Fill(dt);
                con.Close();
                if (CmbLeaveType.Text != "")
                {
                    DataView dataView = new DataView(dt, "LeaveType='" + LeaveType + "'", "", DataViewRowState.CurrentRows);
                    if (dataView.Count > 0)
                    {
                        if (Convert.ToDouble(dataView[0][9]) < 0)
                        {
                            TxtBalanceLeave.Text = "0";
                        }
                        else
                        {
                            TxtBalanceLeave.Text = dataView[0][9].ToString();
                        }
                    }
                }
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    if (TxtBalanceLeave.Text == "0")
                    {
                        MessageBox.Show("There is no Balance Optional Leave", CompanyName);
                        CmbLeaveType.SelectedIndex = -1;
                    }
                    else
                    {
                        Optionleavecalc();
                    }
                }
                else
                {
                    TxtLeaveFrom.Enabled = true;
                    TxtLeaveTo.Enabled = true;
                    DTP1.Visible = true;
                    DTP2.Visible = true;
                }
                if (CmbLeaveType.Text == "Comp Off")
                {
                    if (TxtBalanceLeave.Text == "0")
                    {
                        MessageBox.Show("There is no Comp Off", CompanyName);
                        CmbLeaveType.SelectedIndex = -1;
                    }
                }
                if (CmbLeaveType.Text != "")
                {
                    TxtSubject.Text = "Applied For " + CmbLeaveType.Text;
                }
                else
                {
                    TxtSubject.Text = "";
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

        public void Optionleavecalc()
        {
            cmboptionalleave.Items.Clear();
            string format1 = "yyyy-MM-dd HH:mm:ss";
            string date1 = TxtLeaveReqDate.Text;
            DateTime a1 = Convert.ToDateTime(date1);
            string b1 = a1.ToString(format1);

            DataTable dtdataselect = new DataTable();
            dtdataselect = BL.Selectleave("Optional", "SOptional", Convert.ToDateTime(TxtLeaveReqDate.Text).ToString("dd/MMM/yyyy"));
            for (int i = 0; i < dtdataselect.Rows.Count; i++)
            {
                cmboptionalleave.Items.Add(Convert.ToDateTime(dtdataselect.Rows[i]["leaveDate"].ToString()).ToString("dd/MM/yyyy"));
            }
            cmboptionalleave.Visible = true;
        }

        private void cmboptionalleave_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveFrom.Text = cmboptionalleave.Text;
                TxtLeaveTo.Text = cmboptionalleave.Text;
                TxtLeaveFrom.Enabled = false;
                TxtLeaveTo.Enabled = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cmboptionalleave_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveFrom.Text = cmboptionalleave.Text;
                TxtLeaveTo.Text = cmboptionalleave.Text;
                TxtLeaveFrom.Enabled = false;
                TxtLeaveTo.Enabled = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cmboptionalleave_KeyPress(object sender, KeyPressEventArgs e)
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

        private void cmboptionalleave_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtLeaveFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10)
                    {
                        con.Open();
                        string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                        SqlDataAdapter daa = new SqlDataAdapter(qry1, con);
                        con.Close();

                        String Temp = "";
                        Temp = SW.SWGet_Name("LeaveType", "Tbl_HoildayDatesLeave", "HolidayDate", Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy"));
                        if (Temp != "")
                        {
                            MessageBox.Show("You are selected " + Temp + " date", CompanyName);
                            TxtLeaveFrom.Text = "";
                            return;
                        }
                        if (StrAction == "Save")
                        {
                            
                            //string qry2 = "Select COUNT(*) From Tbl_Attendance Where EmployeeCode='" + TxtEmployeeCode.Text + "' And AttendanceDate>'" + Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy") + "' And AttendanceStatus='Present'";
                            //SqlCommand cmd = new SqlCommand(qry2, con);
                            dt = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", TxtLeaveFrom.Text, "LeaveFrom1");
                            //int _Counts = Convert.ToInt32(cmd.ExecuteScalar());
                            int _Counts = Convert.ToInt32(dt.Rows[0][0].ToString());                           
                            Double Count = 0;
                            
                            if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request") == "")
                            {
                                Count = 0;
                            }
                            else
                            {
                                Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request"));
                            }
                            if (_Counts > Count)
                            {
                                MessageBox.Show("Leave Request for " + TxtLeaveFrom.Text + " should be applied with in " + Count + " working days", CompanyName);
                                TxtLeaveFrom.Clear();
                                TxtLeaveFrom.Focus();
                                return;
                            }
                        }
                        else
                        {
                            if (TxtLeaveReqNo.Text != "")
                            {
                                String LeaveFrom = Convert.ToDateTime(SW.SWGet_Name("LeaveFrom", "Tbl_LeaveRequest", "LeaveRequestNo", TxtLeaveReqNo.Text + '/' + TxtAccountYear.Text)).ToString("dd/MM/yyyy");
                                if (LeaveFrom != TxtLeaveFrom.Text)
                                {
                                    
                                    dt = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", TxtLeaveFrom.Text, "LeaveFrom2");
                                    //string qry2 = "Select COUNT(*) From Tbl_Attendance Where EmployeeCode='" + TxtEmployeeCode.Text + "' And AttendanceDate>'" + Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy") + "' And AttendanceStatus='Present'";
                                    //SqlCommand cmd = new SqlCommand(qry2, con);
                                    int _Counts = Convert.ToInt32(dt.Rows[0][0].ToString());                                           
                                    Double Count = 0;
                                    if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request") == "")
                                    {
                                        Count = 0;
                                    }
                                    else
                                    {
                                        Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request"));
                                    }
                                    if (_Counts > Count)
                                    {
                                        MessageBox.Show("Leave Request for " + TxtLeaveFrom.Text + " should be applied with in " + Count + " working days", CompanyName);
                                        TxtLeaveFrom.Clear();
                                        TxtLeaveFrom.Focus();
                                        return;
                                    }
                                }
                            }
                        }
                    }
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void TxtLeaveTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveTo.Text.Length == 10)
                    {
                        con.Open();
                        string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                        SqlDataAdapter daa = new SqlDataAdapter(qry1, con);
                        con.Close();

                        String Temp = "";
                        Temp = SW.SWGet_Name("LeaveType", "Tbl_HoildayDatesLeave", "HolidayDate", Convert.ToDateTime(TxtLeaveTo.Text).ToString("dd/MMM/yyyy"));
                        if (Temp != "")
                        {
                            MessageBox.Show("You are selected " + Temp + " date", CompanyName);
                            TxtLeaveTo.Text = "";
                            return;
                        }
                    }
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void CmbNoonType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void CmbNoonTypeTo_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text,CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void CmbNoonType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbNoonType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbNoonTypeTo_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbNoonTypeTo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void ChkSpecialLeave_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSpecialLeave.Checked == true)
                {
                    ChkAdvanceLeave.Checked = false;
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

        private void ChkAdvanceLeave_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkAdvanceLeave.Checked == true)
                {
                    ChkSpecialLeave.Checked = false;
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

        private void CmbLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text);
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void FrmLeaveRequest_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "Leave Request", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "Leave Request", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
    }
}
