using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmBRSOpen : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int _intIncNo;   
        DataTable dt = new DataTable();
        string FlagG = "RE";

        public FrmBRSOpen()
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
            FlagG = "RE";

            _intIncNo = SW.SWGetMaxCode1("Tbl_BRSOpenHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
            TxtSlNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo))+FlagG;
            TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            txtCodeGen.Text = Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd");
            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            
        }
        private void CodeGennew()
        {
            try
            {

                FlagG = "RE";

                _intIncNo = SW.SWGetMaxCode1("Tbl_BRSOpenHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMM"));
                TxtSlNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                txtCodeGen.Text = Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd");
                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdRecon);
                SW.SWRowHeaderNo(GrdRecon);
                SW.SWGridColor(GrdSRecon);
                SW.SWRowHeaderNo(GrdSRecon);
                SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP5.Enabled = true;
                CodeGen();
                FillGrid();
                TxtAccountCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashPayments_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCashPayments_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "BRS (Opening)");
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
                if (TxtSlNo.Text == "")
                {
                    MessageBox.Show("Vocher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSlNo.Focus();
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
                    SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdRecon.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP5.Enabled = true;
                    CodeGen();
                    TxtAccountCode.Focus();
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

        private void BtnOk_Click(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Recon":
                        SW.SWComSearch("select distinct SlNo,SlDate,AccountCode,AccountName from Tbl_BRSOpenHd Where AccountYear='" + MdlAuto.StrAccYear + "'", "Recon", "SlNo", "SlDate", this, "where", "Sl No", "Sl Date", "Desc", "AccountCode", "Account Code", "AccountName", "Account Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Paidacc":
                        SW.SWComSearch("Select distinct acccode,accname from Tbl_CashBank where account='Bank A/C'", "Paidacc", "acccode", "accname", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Account":
                        SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account ", "Account", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ByAccount":
                        SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account ", "ByAccount", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Recon":
                        TxtSSlNo.Text = FrmView.listvar;
                        break;

                    case "Paidacc":
                        TxtAccountCode.Text = FrmView.listvar;
                        TxtAccountName.Text = FrmView.ListSubVar;
                        break;

                    case "ByAccount":
                        
                       
                            //if (SW.SWGridCheckReapted(GrdRecon, FrmView.listvar, 2))
                            //{
                                GrdRecon.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GrdRecon.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                
                            //}
                            //else
                            //{
                            //    MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            //}
                       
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

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            try
            {

                if (StrAction == "Save")
                {
                    FlagG = "RE";
                    _intIncNo = SW.SWGetMaxCode1("Tbl_BRSOpenHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMM"));
                    TxtSlNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                }
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = txtCodeGen.Text + TxtSlNo.Text;// + "/" + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("SlNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Receipts", typeof(string)));
                DtData.Columns.Add(new DataColumn("Payments", typeof(string)));
                DtData.Columns.Add(new DataColumn("ClearDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountType", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdRecon.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdRecon.Rows[i].Cells[7].Value) != "" && GrdRecon.Rows[i].Cells[7].Value != null)
                    {
                        DRow = DtData.NewRow();
                        DRow["SlNo"] = Convert.ToString(com);
                        DRow["VoucherNo"] = Convert.ToString(GrdRecon.Rows[i].Cells[0].Value);
                        DRow["VoucherDate"] = Convert.ToDateTime(GrdRecon.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                        DRow["AccountCode"] = Convert.ToString(GrdRecon.Rows[i].Cells[2].Value);
                        DRow["AccountName"] = Convert.ToString(GrdRecon.Rows[i].Cells[3].Value);
                        DRow["ChequeNo"] = Convert.ToString(GrdRecon.Rows[i].Cells[4].Value);
                        DRow["ChequeDate"] = Convert.ToString(GrdRecon.Rows[i].Cells[5].Value);
                        DRow["Flag"] = Convert.ToString(GrdRecon.Rows[i].Cells[6].Value);
                        DRow["Receipts"] = Convert.ToString(GrdRecon.Rows[i].Cells[7].Value);
                        DRow["Payments"] = Convert.ToString(GrdRecon.Rows[i].Cells[8].Value);
                        DRow["ClearDate"] = Convert.ToString(GrdRecon.Rows[i].Cells[9].Value);
                        DRow["Remarks"] = Convert.ToString(GrdRecon.Rows[i].Cells[10].Value);
                        DRow["AccountType"] = Convert.ToString(GrdRecon.Rows[i].Cells[11].Value);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                dt = BL.BRSOpen(com.ToString(), TxtSlDate.Text, TxtAccountYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtAccountCode.Text, TxtAccountName.Text,
                     TxtBalance.Text, TxtTotalReceipts.Text, TxtTotalPayments.Text, TxtDifferenceAmt.Text, TxtSlNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName,
                     (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType, txtCodeGen.Text, FlagG, txtPreviousDayBalance.Text);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdRecon.Rows.Clear();
                    SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP5.Enabled = true;
                    CodeGen();
                    TxtAccountCode.Focus();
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

        public void DisplayDtTable(String SNo, String Type)
        {
            try
            {
                GrdRecon.Rows.Clear();
                string SlNo = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
                dt = BL.SelectBRSOpen(SlNo, Type, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdRecon.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdRecon.Rows.Add();

                        GrdRecon.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdRecon.Rows[i].Cells[4].Value = dt.Rows[i]["ChequeNo"].ToString();
                        GrdRecon.Rows[i].Cells[5].Value = dt.Rows[i]["ChequeDate"].ToString();
                        GrdRecon.Rows[i].Cells[6].Value = dt.Rows[i]["Flag"].ToString();
                        GrdRecon.Rows[i].Cells[7].Value = dt.Rows[i]["Receipts"].ToString();
                        GrdRecon.Rows[i].Cells[8].Value = dt.Rows[i]["Payments"].ToString();
                        if (Convert.ToString(dt.Rows[i]["ClearDate"]) == "")
                        {
                            GrdRecon.Rows[i].Cells[9].Value = "";
                        }
                        else
                        {
                            GrdRecon.Rows[i].Cells[9].Value = Convert.ToDateTime(dt.Rows[i]["ClearDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdRecon.Rows[i].Cells[10].Value = dt.Rows[i]["Remarks"].ToString();
                        GrdRecon.Rows[i].Cells[11].Value = dt.Rows[i]["AccountType"].ToString();
                    }
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String SNo, String Type)
        {
            try
            {
                string SlNo = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
                dt = BL.SelectBRSOpen(SlNo, "SelectHd", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtSlDate.Text = Convert.ToDateTime(dt.Rows[0]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtAccountCode.Text = dt.Rows[0]["AccountCode"].ToString();
                    TxtAccountName.Text = dt.Rows[0]["AccountName"].ToString();
                    TxtBalance.Text = dt.Rows[0]["Balance"].ToString();
                    TxtTotalReceipts.Text = dt.Rows[0]["TotalReceipts"].ToString();
                    TxtTotalPayments.Text = dt.Rows[0]["TotalPayments"].ToString();
                    TxtDifferenceAmt.Text = dt.Rows[0]["DifferenceAmt"].ToString();
                    txtPreviousDayBalance.Text = dt.Rows[0]["Previousdaybal"].ToString();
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
                GrdSRecon.Rows.Clear();
                dt = BL.SelectBRSOpen("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSRecon.Rows.Add();
                        GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                        GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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


        private void TbCtrlCashReceipts_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlRecon.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        DTP5.Enabled = true;
                        GrdRecon.Rows.Clear();
                        CodeGen();
                    }
                    //BtnSubmit.Text = "&Submit";
                }
                if (TbCtrlRecon.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    GrdRecon.Rows.Clear();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdRecon.Rows.Clear();
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        CodeGen();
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

        private void TxtFrom_Enter(object sender, EventArgs e)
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
                            if (TxtSSlNo.Text == "")
                            {
                                dt = BL.SelectBRSOpen("","FromDt","",TxtFrom.Text,TxtTo.Text);
                            }
                            else if (TxtSSlNo.Text != "")
                            {
                                dt = BL.SelectBRSOpen(TxtSSlNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSRecon.Rows.Clear();
                            if (dt.Rows.Count>0)
                            {
                                for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdSRecon.Rows.Add();
                                    GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                                    GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                                    GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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

        private void TxtTo_Enter(object sender, EventArgs e)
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTo_Leave(object sender, EventArgs e)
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
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSSlNo.Text == "")
                            {
                                dt = BL.SelectBRSOpen("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSSlNo.Text != "")
                            {
                                dt = BL.SelectBRSOpen(TxtSSlNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSRecon.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSRecon.Rows.Add();
                                    GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                                    GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                                    GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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

        private void CmbSelect_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbSelect_KeyDown(object sender, KeyEventArgs e)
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

      

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (TxtToDate.Text != "")
                {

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
                TxtFromDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal()
        {
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSlDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Recon");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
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

        private void TxtSSlNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSSlNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Recon");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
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

        private void TxtSSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Recon");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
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

        private void TxtSSlNo_Leave(object sender, EventArgs e)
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

        private void TxtSSlNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSlNo.Text != "")
                {
                    dt = BL.SelectBRSOpen(TxtSSlNo.Text, "TextChanged", "", "", "");
                    GrdSRecon.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSRecon.Rows.Add();
                            GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                            GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                            GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Paidacc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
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

        private void TxtAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtAccountName, LblAcc, 0);
             
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Paidacc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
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

        private void TxtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Paidacc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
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

        private void TxtAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblReceivedHelp.Visible = false;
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
            try
            {
                SW.SWNumeric(TxtBalance.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalReceipts_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtTotalReceipts.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalPayments_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtTotalPayments.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDifferenceAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtDifferenceAmt.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecon_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRecon, 0, 13);
                }
                if (GrdRecon.CurrentCell.ColumnIndex == 2)
                {
                    if (e.KeyCode == Keys.F1)
                    {
                        Callsearch("ByAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
                        FrmV.ShowDialog(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdRecon);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRecon.Rows.Insert(GrdRecon.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecon_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if( GrdRecon.CurrentCell.ColumnIndex==2)
                {
                    
                        Callsearch("ByAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
                        FrmV.ShowDialog(this);
                        //GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    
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

        private void GrdRecon_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRecon.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp.Visible = true;
                }
                else
                {
                    LblHelp.Visible = false;
                }
                if (Convert.ToString(GrdRecon.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdRecon.CurrentRow.Cells[0].Value) == null)
                {
                    GrdRecon.CurrentRow.Cells[1].ReadOnly = true;
                    GrdRecon.CurrentRow.Cells[2].ReadOnly = true;
                    GrdRecon.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdRecon.CurrentRow.Cells[1].ReadOnly = false;
                    GrdRecon.CurrentRow.Cells[2].ReadOnly = false;
                    GrdRecon.CurrentRow.Cells[3].ReadOnly = false;
                }
                LblRowInsert.Visible = true;
                if (GrdRecon.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecon_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSRecon.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                        //FrmReconciliation_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP5.Enabled = false;
                        string Pay = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
                        //string[] Payment;
                        //Payment = Pay.Split("/".ToCharArray());
                        TxtSlNo.Text = Pay.ToString().Substring(6);
                        //TxtAccountYear.Text = Payment[1];
                        TxtSlDate.Text = Convert.ToString(GrdSRecon.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable(FrmView.listvar, "SelectHd");
                        DisplayDtTable(FrmView.listvar, "SelectDt");
                        TbCtrlRecon.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSRecon.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "BRS (Opening)");
                        //FrmReconciliation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectBRSOpen(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "Delete", "", "", "");
                            //DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "GSP", "Delete");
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
                if (TxtAccountCode.Text == "" || TxtAccountName.Text == "")
                {
                    MessageBox.Show("Select Account Code & Account Name", SW.strCompanyName);
                    TxtAccountCode.Focus();
                    return;
                }


                DataTable ds1 = new DataTable();
                dt = BL.SelectBRSOpen(TxtAccountCode.Text, "BtnProcess", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdRecon.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdRecon.Rows.Add();
                        GrdRecon.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdRecon.Rows[i].Cells[2].Value = dt.Rows[i]["ChequeNo"].ToString();
                        GrdRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdRecon.Rows[i].Cells[4].Value = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt.Rows[i]["AccountName"].ToString());
                        GrdRecon.Rows[i].Cells[9].Value = dt.Rows[i]["Flag"].ToString();
                        GrdRecon.Rows[i].Cells[10].Value = dt.Rows[i]["AccountType"].ToString();

                        DataTable SelectDtData2 = new DataTable();
                        DataTable SelectDtData = new DataTable();
                        SelectDtData = BL.SelectReconciliationProcess("SelectDt", dt.Rows[i]["VoucherNo"].ToString(), dt.Rows[i]["Flag"].ToString(), dt.Rows[i]["AccountType"].ToString(), TxtAccountCode.Text, dt.Rows[i]["AccountName"].ToString());
                        if (SelectDtData.Rows.Count > 0)
                        {
                            for (int j = 0; j < SelectDtData.Rows.Count; j++)
                            {
                                if (dt.Rows[i]["AccountType"].ToString() == "R")
                                {
                                    GrdRecon.Rows[i].Cells[5].Value = SelectDtData.Rows[j]["Amount"].ToString();
                                }
                                else
                                {
                                    GrdRecon.Rows[i].Cells[6].Value = SelectDtData.Rows[j]["Amount"].ToString();
                                }
                            }
                        }
                    }
                }
                else
                {
                    GrdRecon.Rows.Clear();
                    MessageBox.Show("No Records", SW.strCompanyName);
                    return;
                }

                Double totreceipts, totpayments, DiffAmt = 0;
                Double Receipts, Payments;
                totreceipts = 0; totpayments = 0;

                for (int i = 0; i < GrdRecon.Rows.Count; i++)
                {
                    Receipts = Convert.ToDouble(GrdRecon.Rows[i].Cells[5].Value);
                    totreceipts = totreceipts + Convert.ToDouble(Receipts);
                    Payments = Convert.ToDouble(GrdRecon.Rows[i].Cells[6].Value);
                    totpayments = totpayments + Convert.ToDouble(Payments);
                }
                TxtTotalReceipts.Text = totreceipts.ToString();
                TxtTotalPayments.Text = totpayments.ToString();
                DiffAmt = Convert.ToDouble(TxtTotalPayments.Text) - Convert.ToDouble(TxtTotalReceipts.Text);
                TxtDifferenceAmt.Text = DiffAmt.ToString();
                MessageBox.Show("Process Completed", SW.strCompanyName);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_TextChanged(object sender, EventArgs e)
        {
            TxtToDate.Clear();
        }

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtToDate.Text != "")
                {
                    if (TxtToDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDate.Text);
                        TxtToDate.Clear();
                        TxtToDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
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

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtToDate);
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

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFromDate);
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

        private void TxtSlDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_BRSOpenHd", "SlDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtSlDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtSlDate.Text = "";
                            MessageBox.Show("Invalid Date");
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

        private void DTP5_Leave(object sender, EventArgs e)
        {
            try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_BRSOpenHd", "SlDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMM"), "", "");
                if (Convert.ToDateTime(TxtSlDate.Text) < Convert.ToDateTime(strmaxdate))
                {
                    TxtSlDate.Text = "";
                    MessageBox.Show("Invalid Date");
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

        private void FrmReconciliation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Reconciliation Statement", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Reconciliation Statement", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void txtPreviousDayBalance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtPreviousDayBalance.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdRecon_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdRecon.CurrentCell.ColumnIndex == 2)
            {
                Callsearch("ByAccount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSOpen");
                FrmV.Show(this);
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlRecon, e);
            base.OnKeyDown(e);

        }
    
    }
}
