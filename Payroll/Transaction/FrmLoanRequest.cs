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
    public partial class FrmLoanRequest : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();

        public FrmLoanRequest()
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
            IntIncNo = SW.SWGetMaxCode("Tbl_LoanRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtLoanRequestNo.Text = "LON" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtLoanRequestDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            //TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        }

        private void FrmLoanRequest_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLoanRequest1);
                SW.SWRowHeaderNo(GrdLoanRequest1);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Loan Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Loan Request");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtLoanRequestDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtEffectiveDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtLoanAmount.Focus();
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
        private void UserProfile()
        {
            TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
            TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
            //LeaveTypeCal();
        }

        private void FrmLoanRequest_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLoanRequest_FormClosing(object sender, FormClosingEventArgs e)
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

                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Loan Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Loan Request");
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertLoanRequest(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLoanRequest(StrFlagtype);
            }
        }

        private void InsertLoanRequest(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_LoanRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtLoanRequestNo.Text = "LON" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            string Checked="";
            if (ChkEliglible.Checked == false)
            {
                Checked = "0";

            }
            else
            {
                Checked = "1";
            }
            DataTable dt = new DataTable();

            dt = BL.LoanRequest(TxtLoanRequestNo.Text + '/' + TxtAccountYear.Text, TxtLoanRequestDate.Text, TxtLoanRequestNo.Text.Substring(3, 4),
                TxtAccountYear.Text, TxtEmployeeCode.Text, TxtLoanAmount.Text, numericUpDownMM.Text, numericUpDownYY.Text, TxtSubject.Text,
                richTxtDescription.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type,TxtEffectiveDate.Text,Checked,TxtRemarks.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);

                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Loan Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Loan Request");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                TxtLoanAmount.Focus();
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
                DataTable Dt = new DataTable();
                dt = BL.SelectLoanRequest(MdlAuto.StrAccYear, TxtEmployeeCode.Text, "", "Checkemp");
                if (dt.Rows.Count > 0)
                {
                    MessageBox.Show("Loan Already taken for this Account year" + dt.Rows[0]["LoanRequestNo"].ToString() + " - " + dt.Rows[0]["LoanAmount"].ToString()+" ");
                    TxtEmployeeCode.Text = "";
                    TxtEmployeeName.Text = "";
                    TxtLoanEligibleAmt.Text = "0.00";
                    return;
                
                }


                if (ChkEliglible.Checked == true)
                {
                    if (TxtRemarks.Text == "")
                    {
                        MessageBox.Show("Please enter Remarks");
                        TxtRemarks.Focus();
                        return;
                    }
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (SW.ChkReverseData("This Request", "Tbl_LoanApproval", "LoanRequestNo", TxtLoanRequestNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        numericUpDownMM.Value = 0;
                        numericUpDownYY.Value = 0;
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

                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        SW.SetFunctionalrights("User Profile", "User Loan Request");
                    }
                    else
                    {
                        SW.SetFunctionalrights("HR", "Loan Request");
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CodeGen();
                    TxtLoanAmount.Focus();
                    numericUpDownMM.Value = 0;
                    numericUpDownYY.Value = 0;

                    TxtEffectiveDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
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

        private void TxtLoanAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtLoanAmount.Text, e);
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
                case "LoanRequest":
                    //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    //String StrSql = "", Where = "Where";
                    //if (TxtTo.Text == "" && TxtFrom.Text == "")
                    //{
                    //    StrSql = "Select Distinct LoanRequestNo,LoanRequestDate From Tbl_LoanRequest Where AccountYear='" + MdlAuto.StrAccYear + "' and EmployeeCode='" + EmployeeCode + "'";
                    //}
                    //else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    //{
                    //    StrSql = "Select Distinct LoanRequestNo,LoanRequestDate From Tbl_LoanRequest Where  AccountYear='" + MdlAuto.StrAccYear + "' and LoanRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'";
                    //}
                   // SW.SWComSearch(StrSql, "LoanRequest", "LoanRequestNo", "LoanRequestDate", this, "" + Where + "", "Loan Request No", "Loan Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select Distinct LoanRequestNo,LoanRequestDate From Tbl_LoanRequest", "LoanRequest", "LoanRequestNo", "LoanRequestDate", this, "", "LoanRequest No", "LoanRequest Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   break;

                case "Employee":
                   if (MdlAuto.UserProfileActivated == 1)
                   {
                      // SW.SWComSearch("Select Distinct EmployeeCode,EmployeeName From Tbl_EmployeeMaster a,UserLocation b Where  a.EmployeeCode=b.Employee and  WorkingStatus='Active' and b.UserName='" + MdlAuto.StrUserName + "'", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch("Select Distinct SwapCardNo,EmployeeName From Tbl_EmployeeMaster a,UserLocation b Where  a.EmployeeCode=b.Employee and  WorkingStatus='Active' and b.UserName='" + MdlAuto.StrUserName + "'", "Employee", "SwapCardNo", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   
                   }
                   else
                   {
                      // SW.SWComSearch("Select Distinct EmployeeCode,EmployeeName From Tbl_EmployeeMaster a where  WorkingStatus='Active' ", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch("Select Distinct SwapCardNo,EmployeeName From Tbl_EmployeeMaster a where  WorkingStatus='Active' ", "Employee", "SwapCardNo", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
          
                   }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "LoanRequest":
                    TxtSLoanRequestNo.Text = FrmView.listvar;
                    break;

                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    break;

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
                            if (TxtSLoanRequestNo.Text == "")
                            {
                                dt = BL.SelectLoanRequest("",TxtFrom.Text, TxtTo.Text, "TxtFrom");
                            }
                            else if (TxtSLoanRequestNo.Text != "")
                            {
                                dt = BL.SelectLoanRequest(TxtLoanRequestNo.Text,TxtFrom.Text,TxtTo.Text,"TxtFrom1");
                            }
                             //GrdLoanRequest1.Rows.Clear();
                            FlxSLoanRequest.Rows.Count = 1;
                            if (dt.Rows.Count>0)
                            {
                                for(int i = 0; i < dt.Rows.Count;i++)
                                {
                                    FlxSLoanRequest.Rows.Add();
                                    FlxSLoanRequest[i + 1, 1] = dt.Rows[i]["LoanRequestNo"].ToString();
                                    FlxSLoanRequest[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    FlxSLoanRequest[i + 1, 3] = Convert.ToDouble(dt.Rows[i]["LoanAmount"]).ToString();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                            if (TxtSLoanRequestNo.Text == "")
                            {
                                dt = BL.SelectLoanRequest("",TxtFrom.Text, TxtTo.Text, "TxtFrom");
                            }
                            else if (TxtSLoanRequestNo.Text != "")
                            {
                                dt = BL.SelectLoanRequest(TxtLoanRequestNo.Text,TxtFrom.Text, TxtTo.Text, "TxtFrom1");
                            }
                            FlxSLoanRequest.Rows.Count = 1;
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlxSLoanRequest.Rows.Add();
                                    FlxSLoanRequest[i + 1, 1] = dt.Rows[i]["LoanRequestNo"].ToString();
                                    FlxSLoanRequest[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    FlxSLoanRequest[i + 1, 3] = Convert.ToDouble(dt.Rows[i]["LoanAmount"]).ToString();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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

        private void TxtSLoanRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LoanRequest");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanRequest");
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

        private void TxtSLoanRequestNo_Enter(object sender, EventArgs e)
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
                SW.VisibleF1Hlp(TxtSLoanRequestNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLoanRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LoanRequest");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanRequest");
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

        private void TxtSLoanRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LoanRequest");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanRequest");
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

        private void TxtSLoanRequestNo_Leave(object sender, EventArgs e)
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

        private void TxtSLoanRequestNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLoanRequestNo.Text != "")
                {
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        dt = BL.SelectLoanRequest(TxtSLoanRequestNo.Text,"","","TxtSloanTxtChanged");
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        dt = BL.SelectLoanRequest(TxtSLoanRequestNo.Text,TxtFrom.Text, TxtTo.Text, "TxtSloanTxtChanged1");
                       // StrSql = "Select Distinct LoanRequestNo,LoanRequestDate,LoanAmount From Tbl_LoanRequest Where LoanRequestNo='" + TxtSLoanRequestNo.Text + "' and LoanRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  and EmployeeCode='" + EmployeeCode + "' order by LoanRequestNo Desc";
                    }

                     //GrdLoanRequest1.Rows.Clear();
                     FlxSLoanRequest.Rows.Count=1;
                     if (dt.Rows.Count>0)
                    {
                        for (int i = 0; i < dt.Rows.Count;i++)
                        {
                            FlxSLoanRequest.Rows.Add();
                            FlxSLoanRequest[i + 1, 1] = dt.Rows[i]["LoanRequestNo"].ToString();
                            FlxSLoanRequest[i + 1, 1] = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                            FlxSLoanRequest[i + 1, 1] = Convert.ToDouble(dt.Rows[i]["LoanAmount"]).ToString();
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
                if (MdlAuto.UserProfileActivated == 1)
                {
                    FillGridEmployee();
                }
                else
                {
                    FillGrid();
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

        private void TpLoanRequest_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpLoanRequest.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        FillGridEmployee();
                    }
                    else
                    {
                        FillGrid();
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    //numericUpDownMM.Value = 0;
                    //numericUpDownYY.Value = 0;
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

        //private void FillGrid()
        //{
        //    GrdLoanRequest1.Rows.Clear();
        //    dt = BL.SelectLoanRequest(MdlAuto.StrAccYear,"", "","FillGrid");
        //    //cmd = new SqlCommand("Select Distinct LoanRequestNo,LoanRequestDate,LoanAmount From Tbl_LoanRequest Where AccountYear='"+ MdlAuto .StrAccYear +"' and EmployeeCode='" + EmployeeCode + "' order by LoanRequestDate Desc", con);
        //     if (dt.Rows.Count>0)
        //    {
        //        for(int i=0;i<dt.Rows.Count;i++)
        //        {
        //            GrdLoanRequest1.Rows.Add();
        //            GrdLoanRequest1.Rows[i].Cells[0].Value = dt.Rows[i]["LoanRequestNo"].ToString();
        //            GrdLoanRequest1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
        //            GrdLoanRequest1.Rows[i].Cells[2].Value =Convert.ToDouble(dt.Rows[i]["LoanAmount"]).ToString();
        //        }
        //    }
        //}
        private void FillGrid()
        {
            //FlxSLoanRequest.Rows.Count();
            DataTable Dt = new DataTable();
            dt = BL.SelectLoanRequest(MdlAuto.StrAccYear, "", "", "FillGrid");
            //cmd = new SqlCommand("Select Distinct LoanRequestNo,LoanRequestDate,LoanAmount From Tbl_LoanRequest Where AccountYear='"+ MdlAuto .StrAccYear +"' and EmployeeCode='" + EmployeeCode + "' order by LoanRequestDate Desc", con);
            FlxSLoanRequest.Rows.Count = 1;
            if (dt.Rows.Count > 0)
           
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxSLoanRequest.Rows.Add();
                    FlxSLoanRequest[i + 1, 1] = dt.Rows[i]["LoanRequestNo"].ToString();
                    FlxSLoanRequest[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    FlxSLoanRequest[i + 1, 3] = Convert.ToDouble(dt.Rows[i]["LoanAmount"]).ToString();
                }
                SW.SWRowHeaderNoComp(FlxSLoanRequest);
            }
            FlxSLoanRequest.ClearFilter(1);
            FlxSLoanRequest.ClearFilter(2);
            FlxSLoanRequest.ClearFilter(3);
        }
        private void FillGridEmployee()
        {
            //FlxSLoanRequest.Rows.Count();
            DataTable Dt = new DataTable();
            dt = BL.SelectLoanRequest(MdlAuto.StrAccYear, MdlAuto.StrUserName, "", "FillGridEmployee");
            //cmd = new SqlCommand("Select Distinct LoanRequestNo,LoanRequestDate,LoanAmount From Tbl_LoanRequest Where AccountYear='"+ MdlAuto .StrAccYear +"' and EmployeeCode='" + EmployeeCode + "' order by LoanRequestDate Desc", con);
            FlxSLoanRequest.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxSLoanRequest.Rows.Add();
                    FlxSLoanRequest[i + 1, 1] = dt.Rows[i]["LoanRequestNo"].ToString();
                    FlxSLoanRequest[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    FlxSLoanRequest[i + 1, 3] = Convert.ToDouble(dt.Rows[i]["LoanAmount"]).ToString();
                }
                SW.SWRowHeaderNoComp(FlxSLoanRequest);
            }
            FlxSLoanRequest.ClearFilter(1);
            FlxSLoanRequest.ClearFilter(2);
            FlxSLoanRequest.ClearFilter(3);
        }
        public void DisplayHtTable(String LoanRequestNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectLoanRequest(LoanRequestNo,"","",Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["LoanRequestNo"].ToString().Split('/');
                    TxtLoanRequestNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtLoanRequestDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    TxtLoanAmount.Text = SelectDtData.Rows[i]["LoanAmount"].ToString();
                    numericUpDownMM.Text = SelectDtData.Rows[i]["LoanPeriodMonth"].ToString();
                    numericUpDownYY.Text = SelectDtData.Rows[i]["LoanPeriodYear"].ToString();
                    TxtSubject.Text = SelectDtData.Rows[i]["Subject"].ToString();
                    if (!string.IsNullOrEmpty(SelectDtData.Rows[i]["EffectiveDate"].ToString()))
                    {
                        TxtEffectiveDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EffectiveDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtEffectiveDate.Text = "";
                    }
                    richTxtDescription.Text = SelectDtData.Rows[i]["Description"].ToString();
                }
            }
        }

        private void TxtLoanAmount_Validated(object sender, EventArgs e)
        {
            try
            {

                if (ChkEliglible.Checked == false)
                {
                    //Double Salary = 0.00;
                    //Salary = Convert.ToDouble(SW.SWGetTblFld("Amount", "Tbl_PayElementMapDt", "EmployeeCode", TxtEmployeeCode.Text, "ElementCode", "SALARY", "", ""));
                    if (TxtLoanAmount.Text != "")
                    {
                        if (TxtLoanEligibleAmt.Text != "")
                        {
                            if (Convert.ToDouble(TxtLoanAmount.Text) > Convert.ToDouble(TxtLoanEligibleAmt.Text))
                            {
                                MessageBox.Show("Maximum Amount Rs." + TxtLoanEligibleAmt.Text + " Allowed", CompanyName);
                                TxtLoanAmount.Text = "0";
                                TxtLoanAmount.Focus();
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

        private void FrmLoanRequest_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan Request", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan Request", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {

                Callsearch("Employee");
                SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanRequest");
                frmv.ShowDialog(this);
            
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {

                if (e.KeyCode != Keys.Escape)
                {
                    int key = (int)Keys.F1;
                    if ((int)e.KeyCode == key)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanRequest");
                        frmv.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                        e.SuppressKeyPress = false;
                    }
                }
        
        }

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanRequest");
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

        private void DtpEff_ValueChanged(object sender, EventArgs e)
        {
            if (DtpEff.Text != "")
            {

                TxtEffectiveDate.Text = Convert.ToDateTime(DtpEff.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            Double Salary = 0.00;
            Double TotalSalary = 0.00;
            Double LoyBo = 0.00;
            Salary = Convert.ToDouble(SW.SWGetTblFld("Salary", "Tbl_PayElementMapHt", "EmployeeCode", TxtEmployeeCode.Text, "", "", "", ""));
            Double Amt = 0.00;
             DataTable Dtee = new DataTable();
             Dtee = BL.SelectLoanRequest(TxtEmployeeCode.Text, "", "", "Loybo");
             if (Dtee.Rows.Count > 0)
             {
                 LoyBo = Convert.ToDouble(Dtee.Rows[0]["bonus"].ToString());
             }
            TotalSalary=Salary+LoyBo;
 
            
            DataTable Dt = new DataTable();
            dt = BL.SelectLoanRequest(TxtEmployeeCode.Text, "", "", "SelectEmployee");
            if (dt.Rows.Count > 0)
            {

                if (dt.Rows[0]["EmployeeCategory"].ToString() == "Staff")
                {
                    if (Convert.ToDouble(dt.Rows[0]["Cnt"].ToString()) > 12 && Convert.ToDouble(dt.Rows[0]["Cnt"].ToString()) <= 59)
                    {
                        Amt = (TotalSalary * 12 * 40) / 100;
                        TxtLoanEligibleAmt.Text = Amt.ToString();
                    }
                    else if (Convert.ToDouble(dt.Rows[0]["Cnt"].ToString()) >= 60)
                    {
                        TxtLoanEligibleAmt.Text = "200000";
                    }
                    else
                    {
                        TxtLoanEligibleAmt.Text = "0.00";
                    }
                }
                else if (dt.Rows[0]["EmployeeCategory"].ToString() == "Worker")
                {
                    if (Convert.ToDouble(dt.Rows[0]["Cnt"].ToString()) > 12 && Convert.ToDouble(dt.Rows[0]["Cnt"].ToString()) <= 59)
                    {
                        //  Amt = (Salary * 12 * 40) / 100;
                        TxtLoanEligibleAmt.Text = "20000";
                    }
                    else if (Convert.ToDouble(dt.Rows[0]["Cnt"].ToString()) >= 60)
                    {
                        TxtLoanEligibleAmt.Text = "30000";
                    }
                    else
                    {
                        TxtLoanEligibleAmt.Text = "0.00";
                    }
                }
                else
                {
                    TxtLoanEligibleAmt.Text = "0.00";
                }


            }
           
        }

        private void ChkEliglible_CheckedChanged(object sender, EventArgs e)
        {
            TxtLoanAmount.Text = "0";
            if (ChkEliglible.Checked == true)
            {
                TxtRemarks.Visible = true;
                s.Visible = true;
                Remarks.Visible = true;
            }
            else
            {
                TxtRemarks.Visible = false;
                s.Visible = false;
                Remarks.Visible = false;
            }
            
        }

        private void DtpEff_Validated(object sender, EventArgs e)
        {
            if (TxtEffectiveDate.Text != "")
            {
                if (TxtLoanRequestDate.Text != "")
                {

                    if (SW.EntryDtChk("Effective Date", Convert.ToDateTime(TxtLoanRequestDate.Text), Convert.ToDateTime(TxtEffectiveDate.Text), "Loan Request Date") == false)
                    {
                        TxtEffectiveDate.Clear();
                        TxtEffectiveDate.Focus();
                    }
                }
            }
        }

        private void GrdLoanRequest11_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (Convert.ToString(GrdLoanRequest1.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdLoanRequest1.CurrentCell.ColumnIndex == 3)
                    {
                        //FrmLoanRequest_Activated("", e);

                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User Loan Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "Loan Request");
                        }
                        
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdLoanRequest1.CurrentRow.Cells[0].Value), "Select");
                        TpLoanRequest.SelectedTab = Add;
                        TxtSLoanRequestNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdLoanRequest1.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmLoanRequest_Activated("", e);

                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User Loan Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "Loan Request");
                        }
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Request", "Tbl_LoanRequestApproval", "LoanRequestNo", Convert.ToString(GrdLoanRequest1.CurrentRow.Cells[0].Value), "", "", "Approval") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectLoanRequest(Convert.ToString(GrdLoanRequest1.CurrentRow.Cells[0].Value), "", "", "Delete");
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

        private void GrdLoanRequest1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLoanRequest1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLoanRequest1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLoanRequest1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxSLoanRequest_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int CurrentRow = FlxSLoanRequest.Row;
                int CurrentRow1 = FlxSLoanRequest.MouseRow;
                if (CurrentRow >= 1 && CurrentRow1 > 0)
                {
                    if (Convert.ToString(FlxSLoanRequest[CurrentRow, 1]) != "")
                    {
                        if (FlxSLoanRequest.ColSel == 4)
                        {
                            //FrmLoanRequest_Activated("", e);

                            if (MdlAuto.UserProfileActivated == 1)
                            {
                                SW.SetFunctionalrights("User Profile", "User Loan Request");
                            }
                            else
                            {
                                SW.SetFunctionalrights("HR", "Loan Request");
                            }

                            StrAction = "Update";
                            DisplayHtTable(Convert.ToString(FlxSLoanRequest[CurrentRow, 1]), "Select");
                            TpLoanRequest.SelectedTab = Add;
                            TxtSLoanRequestNo.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (FlxSLoanRequest.ColSel == 5)
                        {
                            //FrmLoanRequest_Activated("", e);

                            if (MdlAuto.UserProfileActivated == 1)
                            {
                                SW.SetFunctionalrights("User Profile", "User Loan Request");
                            }
                            else
                            {
                                SW.SetFunctionalrights("HR", "Loan Request");
                            }
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (SW.ChkReverseData("This Request", "Tbl_LoanRequestApproval", "LoanRequestNo",(Convert.ToString(FlxSLoanRequest[CurrentRow, 1])), "", "", "Approval") == false)
                            {
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectLoanRequest((Convert.ToString(FlxSLoanRequest[CurrentRow, 1])), "", "", "Delete");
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
                                if (MdlAuto.UserProfileActivated == 1)
                                {
                                    FillGridEmployee();
                                }
                                else
                                {
                                    FillGrid();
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

        private void TxtEffectiveDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEffectiveDate);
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
    

    }
}
