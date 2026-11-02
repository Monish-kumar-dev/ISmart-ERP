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
    public partial class FrmPermissionRequest : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmPermissionRequest()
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
            IntIncNo = SW.SWGetMaxCode("Tbl_PermissionRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtRequestDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
            TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
            TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
            //CmbType.SelectedIndex = 0;
            DataTable LastPetmissiondate = BL.SelectLastPermission(TxtEmployeeCode.Text);
            if (LastPetmissiondate.Rows.Count > 0)
            {
                if (LastPetmissiondate.Rows[0][0].ToString() != "" && LastPetmissiondate.Rows[0][0].ToString() != null)
                {
                    TxtLastPermissionDate.Text = Convert.ToDateTime(LastPetmissiondate.Rows[0][0].ToString()).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtLastPermissionDate.Text = "";
                }
            }
            else
            {
                TxtLastPermissionDate.Text = "";
            }
        }

        private void FrmPermissionRequest_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdPermissionForm);
                SW.SWRowHeaderNo(GrdPermissionForm);
                SW.SetFunctionalrights("HR", "Permission Form");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtFromTime.Focus();
                UserProfile();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPermissionRequest_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPermissionRequest_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Permission Form");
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
                InsertPermission(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertPermission(StrFlagtype);
            }
        }

        private void InsertPermission(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_PermissionRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            DataTable dt = new DataTable();

            Double TotalHours = 0.00;

            String[] StrTotalHours = TxtTotHours.Text.Split(':');

            TotalHours = Convert.ToDouble(StrTotalHours[0]) + Math.Round(Convert.ToDouble(StrTotalHours[1]) / 60, 2);

            if (TotalHours < 0)
            {
                MessageBox.Show("Enter Valid Time HH:MM(24 Hrs. Format)", CompanyName);
                TxtToTime.Focus();
                return;
            }
            dt = BL.PermissionForm(TxtRequestNo.Text + '/' + TxtAccountYear.Text, TxtRequestDate.Text, TxtAccountYear.Text,
                TxtRequestNo.Text.Substring(3, 4), TxtEmployeeCode.Text, TxtDesignationCode.Text, TxtLastPermissionDate.Text,
                TxtFromTime.Text, TxtToTime.Text, TxtTotHours.Text, richTxtDescription.Text, MdlAuto.StrUserName,
                Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type, TotalHours, CmbType.Text, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Permission Form");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbType.SelectedIndex = -1;
                CodeGen();
                TxtFromTime.Focus();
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
                    if (SW.ChkReverseData("This Request", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("This is " + CmbType.Text + " Permission. Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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
                    SW.SetFunctionalrights("HR", "Permission Form");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this); 
                    CmbType.SelectedIndex = -1;
                    StrAction = "Save";
                    CodeGen();
                    TxtFromTime.Focus();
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

        private void TxtFromTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWTime(keyascii, TxtFromTime);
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

        private void TxtToTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWTime(keyascii, TxtToTime);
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

        private void TxtFromTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromTime.Text != "")
                {
                    if (TxtFromTime.Text.Length == 5)
                    {
                        if (TxtToTime.Text != "")
                        {
                            DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                            DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                            TimeSpan TS = DT2 - DT1;
                            TxtTotHours.Text = TS.ToString().Substring(0, 5);
                            if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 1 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                            {
                                MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                TxtToTime.Clear();
                                TxtTotHours.Clear();
                                TxtToTime.Focus();
                            }
                            else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 2)
                            {
                                MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                TxtToTime.Clear();
                                TxtTotHours.Clear();
                                TxtToTime.Focus();
                            }
                            if (CmbType.Text == "Personal")
                            {
                                if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                                {
                                    if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                                    {
                                        TxtTotHours.Text = "02:00";
                                    }
                                    else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) == 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                                    {
                                        TxtTotHours.Text = "01:00";
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Valid Time", CompanyName);
                        TxtTotHours.Clear();
                        TxtFromTime.Clear();
                        TxtFromTime.Focus();
                    }
                }
                else
                {
                    TxtTotHours.Clear();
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

        private void TxtToTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromTime.Text != "")
                {
                    if (TxtToTime.Text != "")
                    {
                        if (TxtToTime.Text.Length == 5)
                        {
                            DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                            DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                            TimeSpan TS = DT2 - DT1;
                            TxtTotHours.Text = TS.ToString().Substring(0, 5);
                            if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 1 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                            {
                                MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                TxtToTime.Clear();
                                TxtTotHours.Clear();
                                TxtToTime.Focus();
                            }
                            else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 2)
                            {
                                MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                TxtToTime.Clear();
                                TxtTotHours.Clear();
                                TxtToTime.Focus();
                            } 
                            if (CmbType.Text == "Personal")
                            {
                                if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                                {
                                    if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                                    {
                                        TxtTotHours.Text = "02:00";
                                    }
                                    else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) == 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                                    {
                                        TxtTotHours.Text = "01:00";
                                    }
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Valid Time", CompanyName);
                            TxtTotHours.Clear();
                            TxtToTime.Clear();
                            TxtToTime.Focus();
                        }
                    }
                }
                else
                {
                    TxtTotHours.Clear();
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "PermissionForm":
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "", Where = "Where";
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        StrSql = "Select Distinct RequestNo,RequestDate From Tbl_PermissionRequest Where EmployeeCode='" + EmployeeCode + "'and AccountYear='"+MdlAuto .StrAccYear +"'  ";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "Select Distinct RequestNo,RequestDate From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'and AccountYear='" + MdlAuto.StrAccYear + "' ";
                    }
                    SW.SWComSearch(StrSql, "PermissionForm", "RequestNo", "RequestDate", this, "" + Where + "", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        private void UserProfile()
        {
            TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
            TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
            //LeaveTypeCal();
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "PermissionForm":
                    TxtSRequestNo.Text = FrmView.listvar;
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
                            if (TxtSRequestNo.Text == "")
                            {
                                StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            else if (TxtSRequestNo.Text != "")
                            {
                                StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and RequestNo='" + TxtSRequestNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            cmd = new SqlCommand(StrSql, con);
                            TheReader = cmd.ExecuteReader();
                            int row = 0;
                            GrdPermissionForm.Rows.Clear();
                            if (TheReader.HasRows)
                            {
                                while (TheReader.Read())
                                {
                                    GrdPermissionForm.Rows.Add();
                                    GrdPermissionForm.Rows[row].Cells[0].Value = TheReader["RequestNo"].ToString();
                                    GrdPermissionForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPermissionForm.Rows[row].Cells[2].Value = TheReader["FromTime"].ToString();
                                    GrdPermissionForm.Rows[row].Cells[3].Value = TheReader["ToTime"].ToString();
                                    row += 1;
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
            finally
            {
                TheReader.Close();
                con.Close();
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
                            if (TxtSRequestNo.Text == "")
                            {
                                StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            else if (TxtSRequestNo.Text != "")
                            {
                                StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and RequestNo='" + TxtSRequestNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            cmd = new SqlCommand(StrSql, con);
                            TheReader = cmd.ExecuteReader();
                            int row = 0;
                            GrdPermissionForm.Rows.Clear();
                            if (TheReader.HasRows)
                            {
                                while (TheReader.Read())
                                {
                                    GrdPermissionForm.Rows.Add();
                                    GrdPermissionForm.Rows[row].Cells[0].Value = TheReader["RequestNo"].ToString();
                                    GrdPermissionForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPermissionForm.Rows[row].Cells[2].Value = TheReader["FromTime"].ToString();
                                    GrdPermissionForm.Rows[row].Cells[3].Value = TheReader["ToTime"].ToString();
                                    row += 1;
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
            finally
            {
                TheReader.Close();
                con.Close();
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

        private void TxtSRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PermissionForm");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionForm");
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

        private void TxtSRequestNo_Enter(object sender, EventArgs e)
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
                SW.VisibleF1Hlp(TxtSRequestNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PermissionForm");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionForm");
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

        private void TxtSRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PermissionForm");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionForm");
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

        private void TxtSRequestNo_Leave(object sender, EventArgs e)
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

        private void TxtSRequestNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSRequestNo.Text != "")
                {
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestNo='" + TxtSRequestNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by RequestNo Desc";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestNo='" + TxtSRequestNo.Text + "' and RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  and EmployeeCode='" + EmployeeCode + "' order by RequestNo Desc";
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    GrdPermissionForm.Rows.Clear();
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdPermissionForm.Rows.Add();
                            GrdPermissionForm.Rows[row].Cells[0].Value = TheReader["RequestNo"].ToString();
                            GrdPermissionForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdPermissionForm.Rows[row].Cells[2].Value = TheReader["FromTime"].ToString();
                            GrdPermissionForm.Rows[row].Cells[3].Value = TheReader["ToTime"].ToString();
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
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void GrdPermissionForm_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPermissionForm.CurrentCell.ColumnIndex == 4)
                    {
                        FrmPermissionRequest_Activated("", e);
                        SW.SetFunctionalrights("HR", "Permission Form");
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value), "Select");
                        TpPermissionForm.SelectedTab = Add;
                        TxtSRequestNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPermissionForm.CurrentCell.ColumnIndex == 5)
                    {
                        FrmPermissionRequest_Activated("", e);
                        SW.SetFunctionalrights("HR", "Permission Form");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Request", "Tbl_PermissionApproval", "RequestNo", Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value), "", "", "Approval") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectPermission(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value),"","","","", "Delete");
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

        private void GrdPermissionForm_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPermissionForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPermissionForm_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPermissionForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpPermissionForm_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpPermissionForm.SelectedTab.Text == "Edit")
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
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void FillGrid()
        {
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            GrdPermissionForm.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where AccountYear='"+MdlAuto .StrAccYear +"' and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdPermissionForm.Rows.Add();
                    GrdPermissionForm.Rows[row].Cells[0].Value = TheReader["RequestNo"].ToString();
                    GrdPermissionForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdPermissionForm.Rows[row].Cells[2].Value = TheReader["FromTime"].ToString();
                    GrdPermissionForm.Rows[row].Cells[3].Value = TheReader["ToTime"].ToString();
                    row += 1;
                }
            }
        }

        public void DisplayHtTable(String RequestNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectPermission(RequestNo,"","","","",Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["RequestNo"].ToString().Split('/');
                    TxtRequestNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtRequestDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());
                    if (SelectDtData.Rows[i]["LastPermissionDate"].ToString() == "" || SelectDtData.Rows[i]["LastPermissionDate"].ToString() == null)
                    {
                        TxtLastPermissionDate.Text = "";
                    }
                    else
                    {
                        TxtLastPermissionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LastPermissionDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    TxtFromTime.Text = SelectDtData.Rows[i]["FromTime"].ToString();
                    TxtToTime.Text = SelectDtData.Rows[i]["ToTime"].ToString();
                    TxtTotHours.Text = SelectDtData.Rows[i]["TotalHours"].ToString();
                    richTxtDescription.Text = SelectDtData.Rows[i]["Reason"].ToString();
                    CmbType.Text = SelectDtData.Rows[i]["PermissionType"].ToString();
                }
            }
        }

        private void FrmPermissionRequest_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "Permission Form", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "Permission Form", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                con = SW.SwotConnection();
                con.Open();
                string _sql = "select count(*) Counts from ViwPermiossionDet where EmployeeCode='" + EmployeeCode + "' and Month(RequestDate)=Month(GetDate()) And PermissionType='Personal'";
                cmd = new SqlCommand(_sql, con);
                int _Counts = Convert.ToInt32(cmd.ExecuteScalar());
                con.Close();
                Double Count = 0;
                if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Permission Count") == "")
                {
                    Count = 0;
                }
                else
                {
                    Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request"));
                }

                if (CmbType.Text == "Personal")
                {
                    if (_Counts >= Count)
                    {
                        MessageBox.Show("Maximum " + Count + " Permission allowed per month", CompanyName);
                        CmbType.SelectedIndex = -1;
                        this.Close();
                    }
                }
                if (CmbType.Text == "Personal")
                {
                    if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                    {
                        if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                        {
                            TxtTotHours.Text = "02:00";
                        }
                        else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) == 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                        {
                            TxtTotHours.Text = "01:00";
                        }
                    }
                }
                else
                {
                    if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                    {
                        DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                        DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                        TimeSpan TS = DT2 - DT1;
                        TxtTotHours.Text = TS.ToString().Substring(0, 5);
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
    }
}
