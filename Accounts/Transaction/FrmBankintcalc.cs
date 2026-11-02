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
    public partial class FrmBankintcalc : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        double Balance;
        double OpenBalance;

        public FrmBankintcalc()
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
            try
            {
                IntIncNo = SW.SWGetMaxCode("tbl_InterestCalcHt", "IncNo", "", "AccYear", MdlAuto.StrAccYear, "");
                TxtSINo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
                TxtSIDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccountYear.Text = MdlAuto.StrAccYear;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLoanRequest_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdEditInt);
                SW.SWRowHeaderNo(GrdEditInt);
                SW.SWRowHeaderNo(GrdBankint);
                SW.SWGridColor(GrdBankint);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtAccNo.Focus();
                TxtFromDt.Text = "01/" + Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy").Substring(3);
                TxtToDt.Text = Convert.ToDateTime("01/" + Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy").Substring(3).ToString()).AddMonths(1).AddDays(-1).ToString("dd/MM/yyyy");
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertInterestCalc(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertInterestCalc(StrFlagtype);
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

        private void InsertInterestCalc(String Type)
        {
            try
            {
                DataTable Data = new DataTable();
                DataTable DataAllocate = new DataTable();
                DataRow Datarow = null;
                Data.Columns.Add(new DataColumn("SINo", typeof(string)));
                Data.Columns.Add(new DataColumn("Date", typeof(string)));
                Data.Columns.Add(new DataColumn("Balance", typeof(string)));
                Data.Columns.Add(new DataColumn("UpdateBalance", typeof(string)));
                Data.Columns.Add(new DataColumn("SNO", typeof(int)));

                for (int i = 0; i < GrdBankint.Rows.Count - 1; i++)
                {
                    Datarow = Data.NewRow();
                    Datarow["SINo"] = TxtSINo.Text + "/" + TxtAccountYear.Text;
                    Datarow["Date"] = Convert.ToDateTime(GrdBankint.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                    Datarow["Balance"] = Convert.ToDouble(GrdBankint.Rows[i].Cells[1].Value);
                    Datarow["UpdateBalance"] = Convert.ToDouble(GrdBankint.Rows[i].Cells[2].Value);
                    Datarow["SNO"] = i + 1;
                    Data.Rows.Add(Datarow);
                    DataAllocate = Data;
                }
                dt = BL.InterestCalc(TxtSINo.Text + '/' + TxtAccountYear.Text, TxtSIDate.Text, TxtAccountYear.Text, TxtFromDt.Text, TxtToDt.Text, TxtAccNo.Text,
                     TxtAccName.Text, TxtBalance.Text, TxtInterest.Text, txtintcalc.Text, Convert.ToInt16(TxtSINo.Text), MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), DataAllocate, Type);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdBankint.Rows.Clear();
                    txtintcalc.Visible = false;
                    lblcal.Visible = false;
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    CodeGen();
                    TxtAccNo.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdBankint))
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
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdBankint.Rows.Clear();
                    StrAction = "Save";
                    CodeGen();
                    TxtBalance.Focus();
                    lblcal.Visible = false;
                    txtintcalc.Visible = false;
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
                case "EditInterest":
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "", Where = "Where";
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        StrSql = "select distinct SINo,SIDt from tbl_InterestCalcHt where AccYear='" + MdlAuto.StrAccYear + "' ";
                        Where = "WHERE";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "select distinct SINo,SIDt from tbl_InterestCalcHt  Where SIDt Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and AccYear='" + MdlAuto.StrAccYear + "'";
                        Where = "Where";
                    }
                    SW.SWComSearch(StrSql, "EditInterest", "SINo", "SIDt", this, "" + Where + "", "SI No", "SI Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Interest":
                    SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank WHERE Account='Bank A/C'", "Interest", " AccCode", "AccName", this, "WHERE", "Bank Account No", "Bank Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "EditInterest":
                        TxtSSno.Text = FrmView.listvar;
                        break;
                    case "Interest":
                        TxtAccNo.Text = FrmView.listvar;
                        TxtAccName.Text = FrmView.ListSubVar;
                        break;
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
                            if (TxtSSno.Text == "")
                            {
                                dt = BL.SelectInterestCalc("","FromDt","",TxtFrom.Text,TxtTo.Text);
                            }
                            else if (TxtSSno.Text != "")
                            {
                                dt = BL.SelectInterestCalc(TxtSSno.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdEditInt.Rows.Clear();
                            if (dt.Rows.Count>0)
                            {
                                for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdEditInt.Rows.Add();
                                    GrdEditInt.Rows[i].Cells[0].Value = dt.Rows[i]["SINo"].ToString();
                                    GrdEditInt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SIDt"].ToString()).ToString("dd/MM/yyyy");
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
                            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            if (TxtSSno.Text == "")
                            {
                                dt = BL.SelectInterestCalc("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSSno.Text != "")
                            {
                                dt = BL.SelectInterestCalc(TxtSSno.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdEditInt.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdEditInt.Rows.Add();
                                    GrdEditInt.Rows[i].Cells[0].Value = dt.Rows[i]["SINo"].ToString();
                                    GrdEditInt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SIDt"].ToString()).ToString("dd/MM/yyyy");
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


        private void TxtSLoanRequestNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSno.Text != "")
                {
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        dt = BL.SelectInterestCalc(TxtSSno.Text,"SelectHt","","","");
                        //StrSql = "select distinct SINo,SIDt from tbl_InterestCalcHt Where SINo='" + TxtSSno.Text + "'";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "" && TxtSSno.Text!="")
                    {
                        dt = BL.SelectInterestCalc(TxtSSno.Text,"FromDt1","",TxtFrom.Text,TxtTo.Text);
                        //StrSql = "select distinct SINo,SIDt from tbl_InterestCalcHt Where SINo='" + TxtSSno.Text + "' and SIDt Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "" && TxtSSno.Text=="")
                    {
                        dt = BL.SelectInterestCalc("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                        //StrSql = "select distinct SINo,SIDt from tbl_InterestCalcHt Where SIDt Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                    }
                    GrdEditInt.Rows.Clear();
                    if (dt.Rows.Count>0)
                    {
                        for(int i=0;i<dt.Rows.Count;i++)
                        {
                            GrdEditInt.Rows.Add();
                            GrdEditInt.Rows[i].Cells[0].Value = dt.Rows[i]["SINo"].ToString();
                            GrdEditInt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SIDt"].ToString()).ToString("dd/MM/yyyy");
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
        }


        private void GrdLoanRequest_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEditInt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLoanRequest_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEditInt);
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
                    GrdBankint.Rows.Clear();
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        CodeGen();
                        StrAction = "Save";
                        lblcal.Visible = false;
                        txtintcalc.Visible = false;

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
            try
            {
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                GrdEditInt.Rows.Clear();
                dt = BL.SelectInterestCalc("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdEditInt.Rows.Add();
                        GrdEditInt.Rows[i].Cells[0].Value = dt.Rows[0]["SINo"].ToString();
                        GrdEditInt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[0]["SIDt"].ToString()).ToString("dd/MM/yyyy");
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

        public void DisplayHtTable(String SINo, String Type)
        {
            try
            {
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectInterestCalc(SINo, Type, "", "", "");
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        String[] StrLeaveRequestNo = SelectDtData.Rows[i]["SINo"].ToString().Split('/');
                        TxtSINo.Text = StrLeaveRequestNo[0];
                        TxtSIDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["SIDt"]).ToString("dd/MM/yyyy");
                        TxtAccountYear.Text = StrLeaveRequestNo[1];
                        TxtAccNo.Text = SelectDtData.Rows[i]["AccNo"].ToString();
                        TxtAccName.Text = SelectDtData.Rows[i]["AccName"].ToString();
                        TxtBalance.Text = Convert.ToDouble(SelectDtData.Rows[i]["Balance"]).ToString();
                        TxtInterest.Text = Convert.ToDouble(SelectDtData.Rows[i]["Interest"]).ToString();
                        TxtFromDt.Text = Convert.ToDateTime(SelectDtData.Rows[i]["FromDt"]).ToString("dd/MM/yyyy");
                        TxtToDt.Text = Convert.ToDateTime(SelectDtData.Rows[i]["ToDt"]).ToString("dd/MM/yyyy");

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

        public void DisplayDtTable(String SINo,String Type)
        {
            try
            {
                GrdBankint.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectInterestCalc(SINo, Type, "", "", "");
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdBankint.Rows.Add();
                        GrdBankint.Rows[i].Cells[0].Value = Convert.ToDateTime(SelectDtData.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                        GrdBankint.Rows[i].Cells[1].Value = Convert.ToDouble(SelectDtData.Rows[i]["Balance"]);
                        GrdBankint.Rows[i].Cells[2].Value = Convert.ToDouble(SelectDtData.Rows[i]["UpdateBalance"]);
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
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "Loan Request", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "Loan Request", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDt.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDt.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Interest");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Interest");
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

        private void TxtAccNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Interest");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Interest");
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

        private void TxtAccNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Interest");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Interest");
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

        private void TxtBalance_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtBalance.Text, e);
            e.Handled = true;
        }

        private void TxtInterest_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtInterest.Text, e);
        }

        private void TxtSSno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditInterest");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Interst");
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

        private void TxtSSno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EditInterest");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Interest");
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

        private void TxtSSno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditInterest");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Interest");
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

        private void GrdEditInt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditInt.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEditInt.CurrentCell.ColumnIndex == 2)
                    {
                        FrmLoanRequest_Activated("", e);
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdEditInt.CurrentRow.Cells[0].Value), "SelectHt");
                        DisplayDtTable(Convert.ToString(GrdEditInt.CurrentRow.Cells[0].Value), "SelectDt");
                        CALCULATE();
                        TpLoanRequest.SelectedTab = Add;
                        TxtSSno.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEditInt.CurrentCell.ColumnIndex == 3)
                    {
                        FrmLoanRequest_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectInterestCalc(Convert.ToString(GrdEditInt.CurrentRow.Cells[0].Value), "Delete","","","");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {

                if (TxtFromDt.Text != "" && TxtToDt.Text != "")
                {
                    if (TxtAccNo.Text != "")
                    {
                        int row = 0;
                        double dblTotBal = 0;
                        DateTime dt1 = Convert.ToDateTime(TxtFromDt.Text);
                        GrdBankint.Rows.Clear();
                        while (dt1 <= Convert.ToDateTime(TxtToDt.Text))
                        {
                            GrdBankint.Rows.Add();
                            GrdBankint.Rows[row].Cells[0].Value = Convert.ToDateTime(dt1).ToString("dd/MM/yyyy");
                            double CloseBal = 0;
                            CloseBal = ShowLedger(Convert.ToString(TxtAccNo.Text), Convert.ToString(dt1));
                            GrdBankint.Rows[row].Cells[1].Value = CloseBal.ToString();
                            dt = BL.SelectInterestCalc("", "BtnProcess", "", dt1.ToString("MM/dd/yyyy"), "");
                            //string Sql = "select Previousdaybal from Tbl_ReconciliationHd where SlDate=CONVERT(datetime,'"+ dt1.ToString("MM/dd/yyyy")+"')+1";
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    if (dt.Rows[i]["Previousdaybal"].ToString() == "")
                                    {
                                        GrdBankint.Rows[row].Cells[2].Value = 0;
                                    }
                                    else
                                    {
                                        GrdBankint.Rows[row].Cells[2].Value = Convert.ToDouble(dt.Rows[i]["Previousdaybal"].ToString());
                                    }
                                }
                            }
                            else
                            {
                                GrdBankint.Rows[row].Cells[2].Value = 0;
                            }

                            dblTotBal = dblTotBal + Convert.ToDouble(GrdBankint.Rows[row].Cells[1].Value);
                            if (Convert.ToDouble(GrdBankint.Rows[row].Cells[1].Value) == 0)
                            {
                                if (row != 0)
                                {
                                    GrdBankint.Rows[row].Cells[1].Value = GrdBankint.Rows[row - 1].Cells[1].Value;

                                }
                            }
                            dt1 = dt1.AddDays(1);
                            row++;

                        }
                        TxtBalance.Text = Convert.ToDouble(GrdBankint.Rows[row - 1].Cells[1].Value).ToString();
                        txtTotBalance.Text = dblTotBal.ToString("F2");
                    }
                    else
                    {
                        MessageBox.Show("Select Bank Account No", SW.strCompanyName);
                    }
                }
                else
                {
                    MessageBox.Show("Select Between Dates", SW.strCompanyName);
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

        public double ShowLedger(String AccountCode,string dtToDate)
        {
            double Clbalance=0;
            if (AccountCode != "")
            {
               string LedgerName = "";
                dt = BL.SelectInterestCalc(AccountCode, "ShwLedger", MdlAuto.StrAccYear, "", "");
               //sql = "select SchCategory,acchead,FlagCrDr,Fallsunder from Tbl_Account where acccode='" + AccountCode + "' and accyear='" + MdlAuto.StrAccYear + "'";               
                if (dt.Rows.Count > 0)
                {
                    LedgerName = dt.Rows[0]["Fallsunder"].ToString();
                }
                if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Investments"))
                {
                    Clbalance = calincome(AccountCode, dtToDate);
                }
                else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses"))
                {
                    Clbalance = calcashbank(AccountCode, dtToDate);
                }              

            }
            return Clbalance;
        }


        public double calcashbank(string LedgerCode, string dtToDate)
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;
            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear));
            string FLAGCRDR = "";
            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank1", MdlAuto.StrAccYear, TxtFrom.Text, "");
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "'";
            if (dt.Rows[0]["amt"].ToString() == "")
            {
                OpenDbAmount = 0.00;
            }
            else
            {
                OpenDbAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank2", MdlAuto.StrAccYear, TxtFrom.Text, "");
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "'";
            if (dt.Rows[0]["amt"].ToString() == "")
            {
                OpenCrAmount = 0.00;
            }
            else
            {
                OpenCrAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", LedgerCode);
            if (opbal < 0)
            {
                OpenBalance = opbal - OpenDbAmount - OpenCrAmount;
            }
            else
            {
                OpenBalance = opbal + OpenDbAmount - OpenCrAmount;
            }


            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank3", MdlAuto.StrAccYear, TxtFromDt.Text, dtToDate);
            //sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(dtToDate).ToString("MM/dd/yyyy") + "'";

            if (dt.Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank4", MdlAuto.StrAccYear, TxtFromDt.Text, dtToDate);
            //sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(dtToDate).ToString("MM/dd/yyyy") + "'";
            if (dt.Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            Balance = (OpenBalance + DbAmount) - CrAmount;
            return Balance;
        }
        public double calincome(String LedgerCode, string dtToDate)
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;
            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear));
            string FLAGCRDR = "";
            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank1", MdlAuto.StrAccYear, TxtFromDt.Text, "");
            // strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "'";
            if (dt.Rows[0]["amt"].ToString() == "")
            {
                OpenDbAmount = 0.00;
            }
            else
            {
                OpenDbAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank2", MdlAuto.StrAccYear, TxtFromDt.Text, "");
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "'";

            if (dt.Rows[0]["amt"].ToString() == "")
            {
                OpenCrAmount = 0.00;
            }
            else
            {
                OpenCrAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", LedgerCode);
            if (opbal < 0)
            {
                OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            }
            else
            {
                OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            }

            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank3", MdlAuto.StrAccYear, TxtFromDt.Text, dtToDate);
            //sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(dtToDate).ToString("MM/dd/yyyy") + "'";
            if (dt.Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }

            dt = BL.SelectInterestCalc(LedgerCode, "CalCashBank4", MdlAuto.StrAccYear, TxtFromDt.Text, dtToDate);
            // sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(dtToDate).ToString("MM/dd/yyyy") + "'";

            if (dt.Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dt.Rows[0]["amt"].ToString());
            }
            Balance = OpenBalance - DbAmount + CrAmount;

            return Balance;
        }
 
        private void BtnCalc_Click(object sender, EventArgs e)
        {
            CALCULATE();
        }
        private void CALCULATE()
        {
            try
            {
                double BalanceSum = 0.00, Interest = 0.00;
                for (int i = 0; i <= GrdBankint.Rows.Count - 1; i++)
                {
                    BalanceSum = BalanceSum + Convert.ToDouble(GrdBankint.Rows[i].Cells[2].Value);
                }
                if (TxtInterest.Text == "")
                {
                    TxtInterest.Text = "0.00";
                }
                Interest = (Convert.ToDouble(TxtInterest.Text) / 100) * (BalanceSum / 365);
                lblcal.Text = "";
                lblcal.Text = "Interest % for the period of  " + Convert.ToDateTime(TxtFromDt.Text).ToString("dd/MM/yyyy") + " to " + Convert.ToDateTime(TxtToDt.Text).ToString("dd/MM/yyyy") + "";
                lblcal.Visible = true;
                txtintcalc.Text = Interest.ToString("F2");
                txtintcalc.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSINo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccountYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSIDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtToDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtintcalc_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxtToDt.Text != "")
                    {
                      
                            if (SW.EntryDtChk("From Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxtToDt.Text), "To Date") == false)
                            {
                                TxtFromDt.Text = "";
                                TxtFromDt.Focus();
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

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDt.Text != "")
                {
                    if (TxtFromDt.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxtToDt.Text), "From Date") == false)
                        {
                            TxtToDt.Text = "";
                            TxtToDt.Focus();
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

        private void GrdBankint_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankint);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankint_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBankint, 0, 13);
                }

                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdBankint);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBankint.Rows.Insert(GrdBankint.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdBankint);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankint_Validated(object sender, EventArgs e)
        {
            double dblTotBal=0;
            double dblTotUpbal=0;
            for (int i = 0; i < GrdBankint.Rows.Count - 1; i++)
            {
                dblTotBal = dblTotBal + Convert.ToDouble(GrdBankint.Rows[i].Cells[1].Value);
                dblTotUpbal = dblTotUpbal + Convert.ToDouble(GrdBankint.Rows[i].Cells[2].Value);
            }
            txtTotBalance.Text = dblTotBal.ToString("F2");
            txtTotalUpBalance.Text = dblTotUpbal.ToString("F2");
        }
    }
}
