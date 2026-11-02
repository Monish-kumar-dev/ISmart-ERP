using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmReconciliation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        SqlConnection con;
        string CurrentStatus = "";
        DataTable DtAllocate = new DataTable();
        DataTable SelectReceiptData = new DataTable();
        DataTable SelectPaymentData = new DataTable();
        String StrAction, StrErrorResult;
        Double EditPaymentPend, EditReceiptPend = 0;
        int _intIncNo;   
        DataTable dt = new DataTable();
        string FlagG = "RE";
        double Balance;

        public FrmReconciliation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
           /* DTP3.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            DTP3.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            DTP4.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            DTP4.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            */
            Watermark();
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

        private void Watermark()
        {
            try
            {              

                TxtSSlNo.ForeColor = Color.Gray;
                TxtSSlNo.Text = "Press F1 For Help";
                this.TxtSSlNo.Leave += new System.EventHandler(this.TxtSSlNo_Leave);
                this.TxtSSlNo.Enter += new System.EventHandler(this.TxtSSlNo_Enter);

                txtAccName.ForeColor = Color.Gray;
                txtAccName.Text = "Press F1 For Help";
                this.txtAccName.Leave += new System.EventHandler(this.txtAccName_Leave);
                this.txtAccName.Enter += new System.EventHandler(this.txtAccName_Enter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            FlagG = "RE";

            TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtSlDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            if (MdlAuto.AccSerialNo == 0)
            {
                _intIncNo = SW.SWGetMaxCode1("Tbl_ReconciliationHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,6)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd"));
            }
            else if (MdlAuto.AccSerialNo == 1)
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ReconciliationHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear,"","");
            }
            TxtSlNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
            txtCodeGen.Text = Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd");
            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            if (TxtAccountCode.Text != "")
            {
                if (SW.ChkRepeatDataTwo("Tbl_ReconciliationHd", "SlDate", Convert.ToDateTime(TxtSlDate.Text).ToString("yyyy-MM-dd"), "AccountCode", TxtAccountCode.Text) == false)
                {
                    txtCodeGen.Text = "";
                    TxtSlDate.Text = "";
                    TxtSlDate.Focus();
                }
            }
            
        }
        private void CodeGennew()
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtSlDate.Text))
                {
                    FlagG = "RE";
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_ReconciliationHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,6)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd"));
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_ReconciliationHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "", "");
                    }
                    TxtSlNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    txtCodeGen.Text = Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd");
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNocomp(FlxGrdRecon);
                SW.SetFunctionalrights("Accounts", "Reconciliation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP5.Enabled = true;
                CodeGen();
                FillGrid();
                TxtAccountCode.Focus();

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                FlxGrdRecon.Cols["Receipts"].Editor = this.c1NumericEdit1;
                FlxGrdRecon.Cols["Payments"].Editor = this.c1NumericEdit1;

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
                SW.SetFunctionalrights("Accounts", "Reconciliation");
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
                if (TxtSlNo.Text == "" || TxtSlDate.Text == "")
                {
                    MessageBox.Show("Vocher No & Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSlNo.Focus();
                }
                else
                {
                    CheckMaxDate();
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

        private void CheckMaxDate()
        {
            for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
            {
                if (FlxGrdRecon[i + 1, 5] != null && FlxGrdRecon[i + 1, 9] != null && FlxGrdRecon[i + 1, 5].ToString() != "" && FlxGrdRecon[i + 1, 9].ToString() != "")
                {                    
                    DateTime SlNoDt = Convert.ToDateTime(TxtSlDate.Text);
                    if (Convert.ToDateTime(FlxGrdRecon[i + 1, 9]) > SlNoDt)
                    {
                        FlxGrdRecon[i + 1, 9] = null;
                    }
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Reconciliation");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    CurrentStatus = "Save";
                    SelectPaymentData.Rows.Clear();
                    SelectReceiptData.Rows.Clear();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtAllocate.Rows.Clear();
                    FlxGrdRecon.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    txtPaymentPend.Clear();
                    txtReceiptPnd.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP5.Enabled = true;
                    CodeGen();
                    TxtAccountCode.Focus();
                    CurrentStatus = "";
                    BtnProcess.Enabled = true;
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
                txtAccCode.Clear();
                txtAccName.Clear();
               
                TxtSSlNo.Clear();
          
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                Watermark();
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
                    case "Paidacc":
                        SW.SWComSearch("Select distinct acccode,accname from Tbl_CashBank where account='Bank A/C'", "Paidacc", "acccode", "accname", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Account":
                        SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account ", "Account", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Recon":
                        string str1 = "select distinct SlNo,SlDate from Tbl_ReconciliationHd  where AccountYear='" + MdlAuto.StrAccYear + "' and SlDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (txtAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "AccountCode=" + "'" + txtAccCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "Recon", "SlNo", "SlDate", this, "where", "Serial No", "As on Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Acct":
                        string str = "select distinct AccountCode,AccountName from Tbl_ReconciliationHd where AccountYear='" + MdlAuto.StrAccYear + "' and SlDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtSSlNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "SlNo=" + "'" + TxtSSlNo.Text + "'";
                        }
                        SW.SWComSearch(str, "Acct", "AccountCode", "AccountName", this, "where", "Account Code", "Account Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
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
                    case "Acct":
                        txtAccCode.Text = FrmView.listvar;
                        txtAccName.Text = FrmView.ListSubVar;
                        break;

                    case "Paidacc":
                        TxtAccountCode.Text = FrmView.listvar;
                        TxtAccountName.Text = FrmView.ListSubVar;
                        FlxGrdRecon.Rows.Count = 1;

                        if (SW.ChkRepeatDataTwo("Tbl_ReconciliationHd", "SlDate", Convert.ToDateTime(TxtSlDate.Text).ToString("yyyy-MM-dd"), "AccountCode", TxtAccountCode.Text) == false)
                        {
                            txtCodeGen.Text = "";
                            TxtSlDate.Text = "";
                            TxtSlDate.Focus();
                        }
                        //calcclosingbalance();
                        break;

                    case "Account":
                        int RowCount = FlxGrdRecon.Rows.Count;
                        int select=FlxGrdRecon.Row;                        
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
                    CodeGennew();
                }

                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = txtCodeGen.Text + TxtSlNo.Text;// + "/" + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("SlNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData.Columns.Add(new DataColumn("Receipts", typeof(string)));
                DtData.Columns.Add(new DataColumn("Payments", typeof(string)));
                DtData.Columns.Add(new DataColumn("ClearDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountType", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                //for (int i = 0; i < FlxGrdRecon.RowCount - 1; i++)
                for (int i = 0, y = 1; i < FlxGrdRecon.Rows.Count - 1; i++, y++)
                {
                    string ss = Convert.ToString(FlxGrdRecon[y, "ClearDate"]);
                    if (Convert.ToString(FlxGrdRecon[y, "ClearDate"]) != "" && FlxGrdRecon[y, "ClearDate"] != null && FlxGrdRecon[y, "ChkFlag"].ToString() == "1")
                   // if (Convert.ToString(FlxGrdRecon[i, "ClearDate"]) != "")
                    {
                        DRow = DtData.NewRow();
                        DRow["SlNo"] = Convert.ToString(com);
                        DRow["VoucherNo"] = FlxGrdRecon[y, "VoucherNo"];
                        DRow["VoucherDate"] = FlxGrdRecon[y, "VoucherDate"];
                        DRow["AccountCode"] = FlxGrdRecon[y, "AccountCode"];
                        DRow["AccountName"] = FlxGrdRecon[y, "AccountName"];
                        DRow["ChequeNo"] = FlxGrdRecon[y, "ChequeNo"];
                       // DRow["ChequeDate"] = FlxGrdRecon[y, "ChequeDate"];
                        if (Convert.ToString(FlxGrdRecon[y, "ChequeDate"]) == "" && FlxGrdRecon[y, "ChequeDate"] == null)
                        {
                            DRow["ChequeDate"] = "1900/01/01";
                        }
                        else
                        {
                            DRow["ChequeDate"] = Convert.ToDateTime(FlxGrdRecon[y, "ChequeDate"]).ToString("dd/MM/yyyy");
                        }

                        DRow["Receipts"] = FlxGrdRecon[y, "Receipts"];
                        DRow["Payments"] = FlxGrdRecon[y, "Payments"];
                        DRow["ClearDate"] = FlxGrdRecon[y, "ClearDate"];
                        DRow["Flag"] = FlxGrdRecon[y, "TransactionType"];
                        DRow["AccountType"] = FlxGrdRecon[y, "AccountType"];
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                dt = BL.Reconciliation(com.ToString(), TxtSlDate.Text, TxtAccountYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtAccountCode.Text, TxtAccountName.Text,
                     TxtBalance.Text, TxtTotalReceipts.Text, TxtTotalPayments.Text, TxtDifferenceAmt.Text, TxtSlNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName,
                     (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType, txtCodeGen.Text, FlagG, txtPreviousDayBalance.Text);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Serial No is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    CurrentStatus = "Save";
                    DtAllocate.Rows.Clear();
                    DtData.Rows.Clear();
                    FlxGrdRecon.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SelectPaymentData.Rows.Clear();
                    SelectReceiptData.Rows.Clear();
                    SW.SetFunctionalrights("Accounts", "Reconciliation");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP5.Enabled = true;
                    CodeGen();
                    TxtAccountCode.Focus();
                    CurrentStatus = "";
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
                FlxGrdRecon.Rows.Count = 1;
                string SlNo = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
                dt = BL.SelectReconciliation(SlNo, Type, "", "", "", "");
                int row = dt.Rows.Count;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                    {
                        FlxGrdRecon.Rows.Add();
                        FlxGrdRecon[y, "VoucherNo"] = dt.Rows[i]["VoucherNo"].ToString();
                        FlxGrdRecon[y, "VoucherDate"] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        FlxGrdRecon[y, "AccountCode"] = dt.Rows[i]["AccountCode"].ToString();
                        FlxGrdRecon[y, "AccountName"] = dt.Rows[i]["AccountName"].ToString();
                        FlxGrdRecon[y, "ChequeNo"] = dt.Rows[i]["ChequeNo"].ToString();
                        // FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(dt.Rows[i]["ChequeDate"]).ToString("dd/MM/yyyy");
                        if (Convert.ToString(dt.Rows[i]["ChequeDate"]) == "")
                        {
                            FlxGrdRecon[y, "ChequeDate"] = "";
                        }
                        else
                        {
                            FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(dt.Rows[i]["ChequeDate"]).ToString("dd/MM/yyyy");
                        }
                        //FlxGrdRecon[y, "Flag"] = dt.Rows[i]["Flag"].ToString();
                        FlxGrdRecon[y, "Receipts"] = dt.Rows[i]["Receipts"].ToString();
                        FlxGrdRecon[y, "Payments"] = dt.Rows[i]["Payments"].ToString();
                        // FlxGrdRecon[y, "ClearDate"] = Convert.ToDateTime(dt.Rows[i]["ClearDate"]).ToString("dd/MM/yyyy");
                        if (Convert.ToString(dt.Rows[i]["ClearDate"]) == "")
                        {
                            FlxGrdRecon[y, "ClearDate"] = "";
                        }
                        else
                        {
                            FlxGrdRecon[y, "ClearDate"] = Convert.ToDateTime(dt.Rows[i]["ClearDate"]).ToString("dd/MM/yyyy");
                        }
                        //FlxGrdRecon[y, "Remarks"] = dt.Rows[i]["Remarks"].ToString();
                        //FlxGrdRecon[y, "AccountType"] = dt.Rows[i]["AccountType"].ToString();
                        FlxGrdRecon[y, "TransactionType"] = dt.Rows[i]["Flag"].ToString();
                        FlxGrdRecon[y, "AccountType"] = dt.Rows[i]["AccountType"].ToString();
                        FlxGrdRecon[y, "ChkFlag"] = "1";

                    }
                    SW.SWRowHeaderNocomp(FlxGrdRecon);
                }
                else
                {
                    FlxGrdRecon.Rows.Count = 2;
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
                FlxGrdRecon.Rows.Count = 1;
                string SlNo = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
                dt = BL.SelectReconciliation(SlNo, Type, "", "", "", "");
                if (dt.Rows.Count > 0)
                {

                    EditPaymentPend = 0; EditReceiptPend = 0;
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtSlDate.Text = Convert.ToDateTime(dt.Rows[0]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtAccountCode.Text = dt.Rows[0]["AccountCode"].ToString();
                    TxtAccountName.Text = dt.Rows[0]["AccountName"].ToString();
                    TxtBalance.Text = dt.Rows[0]["Balance"].ToString();
                    EditPaymentPend = Convert.ToDouble(dt.Rows[0]["TotalPayments"].ToString());
                    EditReceiptPend = Convert.ToDouble(dt.Rows[0]["TotalReceipts"].ToString());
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
                dt = BL.SelectReconciliation("", "FillGrid", MdlAuto.StrAccYear, "", "", "");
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
        private void FillGrid1()
        {
            try
            {
                GrdSRecon.Rows.Clear();
                dt = BL.SelectReconciliation("", "FillGrid1", MdlAuto.StrAccYear, "", "", "");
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
                        SW.SetFunctionalrights("Accounts", "Reconciliation");
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SelectPaymentData.Rows.Clear();
                        SelectReceiptData.Rows.Clear();
                        DtAllocate.Rows.Clear();
                        FlxGrdRecon.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        DTP5.Enabled = true;
                        TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtSlDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                        BtnProcess.Enabled = true;
                        //CodeGen();

                    }
                    
                    //BtnSubmit.Text = "&Submit";
                }
                if (TbCtrlRecon.SelectedTab.Text == "Edit")
                {
                    DtAllocate.Rows.Clear();
                    SelectPaymentData.Rows.Clear();
                    SelectReceiptData.Rows.Clear();
                    FlxGrdRecon.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    //CodeGen();
                    FillGrid1();
                    //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    //}
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    Watermark();
                    BtnProcess.Enabled = false;
                }
                else
                {
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                    //StrAction = "Save";
                    //BtnSubmit.Text = "&Submit";
                    //SW.SWCntrlsClear(this);
                    //SelectPaymentData.Rows.Clear();
                    //SelectReceiptData.Rows.Clear();
                    //FlxGrdRecon.Rows.Count = 1;
                    //CodeGen();
                    BtnProcess.Enabled = true;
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //                if (TxtSSlNo.Text == "")
            //                {
            //                    dt = BL.SelectReconciliation("","FromDt","",TxtFrom.Text,TxtTo.Text,"");
            //                }
            //                else if (TxtSSlNo.Text != "")
            //                {
            //                    dt = BL.SelectReconciliation(TxtSSlNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                GrdSRecon.Rows.Clear();
            //                if (dt.Rows.Count>0)
            //                {
            //                    for(int i=0;i<dt.Rows.Count;i++)
            //                    {
            //                        GrdSRecon.Rows.Add();
            //                        GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
            //                        GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
            //                        GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
            //                    }
            //                }
            //            }
            //        }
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        //TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                //TxtFrom.Text = "";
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
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        //TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                               // TxtFrom.Text = "";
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //                if (TxtSSlNo.Text == "")
            //                {
            //                    dt = BL.SelectReconciliation("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                else if (TxtSSlNo.Text != "")
            //                {
            //                    dt = BL.SelectReconciliation(TxtSSlNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                GrdSRecon.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdSRecon.Rows.Add();
            //                        GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
            //                        GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
            //                        GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
            //                    }
            //                }
            //            }
            //        }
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
                            //TxtTo.Text = "";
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                if (TxtSSlNo.Text == "Press F1 For Help")
                {
                    TxtSSlNo.Text = "";
                    TxtSSlNo.ForeColor = Color.Black;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                if (TxtSSlNo.Text.Length == 0)
                {
                    TxtSSlNo.Text = "Press F1 For Help";
                    TxtSSlNo.ForeColor = Color.LightGray;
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

        private void TxtSSlNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Paidacc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                if (e.KeyChar.ToString() != "-")
                {
                    SW.SWNumeric(TxtBalance.Text, e);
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
            /*
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRecon, 0, 13);
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdRecon);
                }

                if (GrdRecon.CurrentCell.ColumnIndex == 9)
                {
                    if (e.KeyCode == Keys.Delete)
                    {
                        GrdRecon.CurrentRow.Cells[9].Value = "";
                    }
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
            }*/
        }

        private void GrdRecon_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            /*
            try
            {
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void GrdRecon_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            /*try
            {
                int selectedRow = FlxGrdRecon.Row;

                if (FlxGrdRecon.ColSel == 9)
                {
                    GrdRecon.EndEdit();
                }

                if (FlxGrdRecon.ColSel == 1)
                {

                }
                else
                {

                }
                if (Convert.ToString(FlxGrdRecon[selectedRow, 1]) == "" || Convert.ToString(FlxGrdRecon[selectedRow, 1]) == null)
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
                CalculateTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void GrdRecon_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            /*
            try
            {

                for (int i = 0; i < FlxGrdRecon.Rows.Count; i++)
                {
                    if (FlxGrdRecon[i, 6] != null && FlxGrdRecon[i, 10] != null && FlxGrdRecon[i, 6].ToString() != "" && FlxGrdRecon[i, 10].ToString() != "")
                    {
                        DateTime CheckDate = Convert.ToDateTime(FlxGrdRecon[i, 9].ToString());
                        DateTime ClearanceDate = Convert.ToDateTime(FlxGrdRecon[i, 10].ToString());
                        if (CheckDate > ClearanceDate)
                        {
                            MessageBox.Show("Cheque Date Should be Greater Than Clearance Date");
                            FlxGrdRecon[i, 10] = "";
                        }
                    }
                }

                CalculateTotal();
                LblRowInsert.Visible = false;
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }*/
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
                        CurrentStatus = "Update";
                        SW.SetFunctionalrights("Accounts", "Reconciliation");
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
                   
                        LoadData();
                        CurrentStatus = "";
                        //if (txtReceiptPnd.Text == "") txtReceiptPnd.Text = "0";
                        //if (TxtTotalReceipts.Text == "") TxtTotalReceipts.Text = "0";
                        //if (txtPaymentPend.Text == "") txtPaymentPend.Text = "0";
                        //if (TxtTotalPayments.Text == "") TxtTotalPayments.Text = "0";
                        //txtReceiptPnd.Text = (Convert.ToDouble(txtReceiptPnd.Text) + Convert.ToDouble(TxtTotalReceipts.Text)).ToString();
                        //txtPaymentPend.Text = (Convert.ToDouble(txtPaymentPend.Text) + Convert.ToDouble(TxtTotalPayments.Text)).ToString();
                        TbCtrlRecon.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnProcess.Enabled = false;
                    }
                    else if (GrdSRecon.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Reconciliation");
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
                            DeleteDtData = BL.SelectReconciliation(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "Delete", MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy HH:mm"), "", "");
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

        private void LoadData()
        {   
            if (TxtAccountCode.Text == "" || TxtAccountName.Text == "")
            {
                MessageBox.Show("Select Account Code & Account Name", SW.strCompanyName);
                TxtAccountCode.Focus();
                return;
            }
            else if (TxtBalance.Text == "")
            {
                MessageBox.Show("Bank Balance should not be empty", SW.strCompanyName);
                TxtBalance.Focus();
                return;
            }


            string AccName="", PayeeName="";
            DataTable ds1 = new DataTable();
            dt = BL.SelectReconciliation(TxtAccountCode.Text, "BtnProcess", "", TxtSlDate.Text, "", "");
            if (dt.Rows.Count > 0)
            {
                double TotalCashinHand = 0, CashinHand = 0;
                //for (int i = 0; i < dt.Rows.Count; i++)
                for (int i = 0, y = FlxGrdRecon.Rows.Count - 1; i < dt.Rows.Count; i++, y++)
                {
                    String VoucNo = "";
                    FlxGrdRecon.Rows.Add();
                    FlxGrdRecon[y, "VoucherNo"] = dt.Rows[i]["VoucherNo"].ToString();
                    FlxGrdRecon[y, "VoucherDate"] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                    FlxGrdRecon[y, "AccountCode"] = dt.Rows[i]["AccountName"].ToString();
                    FlxGrdRecon[y, "AccountName"] = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt.Rows[i]["AccountName"].ToString());

                    AccName=SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt.Rows[i]["AccountName"].ToString());
                    PayeeName = SW.SWGet_Name("PayeeName", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString());


                    if (PayeeName != "")
                    {
                        if (AccName.ToUpper() != PayeeName.ToUpper())
                        {
                            FlxGrdRecon[y, "AccountName"] = AccName + " - " + PayeeName;
                        }
                    }


                    
                    FlxGrdRecon[y, "ChequeNo"] = dt.Rows[i]["ChequeNo"].ToString();
                    if (dt.Rows[i]["Flag"].ToString() == "BP")
                    {
                        if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString()) == "Cheque")
                        {
                            VoucNo = SW.SWGet_Name("VoucherNo", "Tbl_ChequeReleaseDt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString());
                            if (VoucNo == "")
                            {
                                FlxGrdRecon.Rows[y].StyleNew.BackColor = Color.Lavender;
                            }
                            if (SW.SWGet_Name("ChequeDate", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString()) != "")
                            {
                                FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(SW.SWGet_Name("ChequeDate", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString())).ToString("dd/MM/yyyy");
                            }
                        }
                        else if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString()) == "RTGS")
                        {
                            VoucNo = "1";
                            FlxGrdRecon.Rows[y].StyleNew.BackColor = Color.BurlyWood;
                            DataTable DtRTGS = new DataTable();
                            DtRTGS = BL.SelectReconciliation(dt.Rows[i]["VoucherNo"].ToString(), "UTRDetail", MdlAuto.StrAccYear, "", "", FlxGrdRecon[y, "AccountCode"].ToString());
                            if (DtRTGS.Rows.Count > 0)
                            {
                                FlxGrdRecon[y, "ChequeNo"] = DtRTGS.Rows[0]["UTRNo"].ToString();
                                if (DtRTGS.Rows[0]["UTRDate"].ToString() != "NULL" && DtRTGS.Rows[0]["UTRDate"].ToString() != "")
                                {
                                    FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(DtRTGS.Rows[0]["UTRDate"].ToString()).ToString("dd/MM/yyyy");
                                    FlxGrdRecon[y, "ClearDate"] = Convert.ToDateTime(DtRTGS.Rows[0]["UTRDate"].ToString()).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    FlxGrdRecon[y, "ChequeDate"] = null;
                                    FlxGrdRecon[y, "ClearDate"] = null;
                                }
                            }
                        }
                        else
                        {
                            VoucNo = "1";
                        }
                    }
                    if (string.IsNullOrEmpty(Convert.ToString(FlxGrdRecon[y, "ClearDate"])) && !string.IsNullOrEmpty(dt.Rows[i]["ClearDate"].ToString()))
                    {
                        FlxGrdRecon[y, "ClearDate"] = dt.Rows[i]["ClearDate"].ToString();
                    }
                    FlxGrdRecon[y, "ChkFlag"] = dt.Rows[i]["EditFlag"].ToString();

                    if (FlxGrdRecon[y, "ChkFlag"].ToString() == "0")
                    {
                        FlxGrdRecon.Rows[y].StyleNew.BackColor = Color.Cyan;
                    }
                    if (dt.Rows[i]["VoucherNo"].ToString().Length <= 4)
                    {
                        FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(SW.SWGet_Name("ChequeDate", "Tbl_BRSOpenDt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString())).ToString("dd/MM/yyyy");
                    }
                    FlxGrdRecon[y, "TransactionType"] = dt.Rows[i]["Flag"].ToString();
                    FlxGrdRecon[y, "AccountType"] = dt.Rows[i]["AccountType"].ToString();

                    DataTable SelectDtData2 = new DataTable();
                    DataTable ReceiptPaymentDT = new DataTable();
                    ReceiptPaymentDT = BL.SelectReconciliationProcess("SelectDt", dt.Rows[i]["VoucherNo"].ToString(), dt.Rows[i]["Flag"].ToString(), dt.Rows[i]["AccountType"].ToString(), TxtAccountCode.Text, dt.Rows[i]["AccountName"].ToString());
                    if (ReceiptPaymentDT.Rows.Count > 0)
                    {
                        for (int j = 0; j < ReceiptPaymentDT.Rows.Count; j++)
                        {
                            if (dt.Rows[i]["AccountType"].ToString() == "R")
                            {
                                FlxGrdRecon[y, "Receipts"] = ReceiptPaymentDT.Rows[j]["Amount"].ToString();
                                if (FlxGrdRecon[y, "Receipts"] == null)
                                {
                                    FlxGrdRecon[y, "Receipts"] = 0;
                                }
                            }
                            else
                            {
                                FlxGrdRecon[y, "Payments"] = ReceiptPaymentDT.Rows[j]["Amount"].ToString();
                                if (VoucNo == "")
                                {
                                    CashinHand = Convert.ToDouble(ReceiptPaymentDT.Rows[j]["Amount"].ToString());
                                    TotalCashinHand = TotalCashinHand + CashinHand;
                                }
                                else if (VoucNo != "" && FlxGrdRecon[y, "ChkFlag"].ToString() == "0")
                                {
                                    CashinHand = Convert.ToDouble(ReceiptPaymentDT.Rows[j]["Amount"].ToString());
                                    TotalCashinHand = TotalCashinHand + CashinHand;
                                }
                                if (FlxGrdRecon[y, "Payments"] == null)
                                {
                                    FlxGrdRecon[y, "Payments"] = 0;
                                }
                            }
                        }
                    }
                }
                SW.SWRowHeaderNoComp(FlxGrdRecon);
                TxtCashinHand.Text = Convert.ToString(TotalCashinHand);
                calcclosingbalance();
                CalculateTotal();
                MessageBox.Show("Process Completed", SW.strCompanyName);
            }
            else
            {
                calcclosingbalance();
                //FlxGrdRecon.Clear();
                MessageBox.Show("No Records", SW.strCompanyName);
                return;
            }

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                this.Cursor = Cursors.WaitCursor;
                FlxGrdRecon.Rows.Count = 1;
                FlxGrdRecon.Rows.Count = 2;
                LoadData();
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void calcclosingbalance()
        {
            string sql;
            string LedgerName = "";
            con = SW.SwotConnection();
            con.Open();
            DataSet dsAccount = new DataSet();
            SqlDataAdapter da = new SqlDataAdapter();
            //for (int i = 0; i < Grdbrs.Rows.Count - 1; i++)
            //{
                dsAccount = new DataSet();
                sql = "select SchCategory,acchead,FlagCrDr,Fallsunder from Tbl_Account where acccode='" + TxtAccountCode.Text + "' and accyear='" + MdlAuto.StrAccYear + "'";
                da = new SqlDataAdapter(sql, con);
                da.Fill(dsAccount, "Tbl_Account");
                if (dsAccount.Tables[0].Rows.Count > 0)
                {
                    LedgerName = dsAccount.Tables[0].Rows[0]["Fallsunder"].ToString();
                }
                if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Capital Account") || (LedgerName == "Sales Accounts") || (LedgerName == "Loans (Liability)") || (LedgerName == "Branch/Divisions") || (LedgerName == "Suspense A/C"))
                {
                    calincome(TxtAccountCode.Text, 0);

                }
                else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses") || (LedgerName == "Investments") || (LedgerName == "Purchase Accounts") || (LedgerName == "Misc.Expenses(ASSET)"))
                {
                    calcashbank(TxtAccountCode.Text, 0);

                }
                con.Close();

                SelectPaymentData = new DataTable();
                
                SelectPaymentData = BL.SelectBRSAmount(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy"),"P", "", TxtAccountCode.Text);
                if (SelectPaymentData.Rows.Count > 0)
                {
                    if (SelectPaymentData.Rows[0]["Amt"].ToString() == "")
                    {
                        txtPaymentPend.Text = "0";
                    }
                    else
                    {
                        txtPaymentPend.Text = Convert.ToString(Convert.ToDouble(SelectPaymentData.Rows[0]["Amt"]) - Convert.ToDouble(TxtCashinHand.Text));
                    }
                }
                else
                {
                    txtPaymentPend.Text="0";
                }


                SelectReceiptData = new DataTable();
                SelectReceiptData = BL.SelectBRSAmount(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy"), "R", "", TxtAccountCode.Text);
                if (SelectReceiptData.Rows.Count > 0)
                {
                    if (SelectReceiptData.Rows[0]["Amt"].ToString() == "")
                    {
                        txtReceiptPnd.Text = "0";
                    }
                    else
                    {
                        txtReceiptPnd.Text = Convert.ToDouble(SelectReceiptData.Rows[0]["Amt"].ToString()).ToString();
                    }
                }
                else
                {
                    txtReceiptPnd.Text = "0";
                }
                if (TxtCashinHand.Text == "") TxtCashinHand.Text = "0.00";
                if (txtBalanceAsperBank.Text == "") txtBalanceAsperBank.Text = "0.00";
                if (txtLedgerBalance.Text == "") txtLedgerBalance.Text = "0.00";
                if (TxtBalance.Text == "") TxtBalance.Text = "0.00";

                DataTable DtGetBank = new DataTable();
                DtGetBank = BL.SelectBRSRepot(TxtAccountCode.Text, TxtFromDate.Text, TxtToDate.Text, 0, MdlAuto.StrAccYear, "GetBankBalance");
                if (DtGetBank.Rows.Count > 0)
                {
                    txtBalanceAsperBank.Text = DtGetBank.Rows[0]["Balance"].ToString();//((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text) + Convert.ToDouble(TxtCashinHand.Text)) - Convert.ToDouble(txtReceiptPnd.Text)).ToString();
                } 

                //txtBalanceAsperBank.Text = Math.Round(((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text)) + Convert.ToDouble(TxtCashinHand.Text) - Convert.ToDouble(txtReceiptPnd.Text)), 2).ToString();
                TxtDifferenceAmt.Text = Math.Round(((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text) + Convert.ToDouble(TxtCashinHand.Text)) - Convert.ToDouble(txtReceiptPnd.Text)) - Convert.ToDouble(txtBalanceAsperBank.Text), 2).ToString();
          
        }
        public void calcashbank(string strBankCode, int irow)
        {
            double opbal; double DbAmount; double CrAmount; //double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0;
     

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", strBankCode, "AccYear", MdlAuto.StrAccYear));

            string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", strBankCode);

     
            string FLAGCRDR = "";
         

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", strBankCode);
          


            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }

         
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }

            if (FLAGCRDR == "C")
            {
                Balance = (-opbal + DbAmount) - CrAmount;
            }
            else
            {
                Balance = (opbal + DbAmount) - CrAmount;
            }
            if (strBankCode == "A00043")
            {
                txtLedgerBalance.Text = (-Math.Round(Balance,2)).ToString();
            }
            else
            {
                txtLedgerBalance.Text = Math.Round(Balance,2).ToString();
            }
    

        }
        public void calincome(string strBankCode, int irow)
        {
            double opbal; double DbAmount; double CrAmount;// double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0;
          

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", strBankCode, "AccYear", MdlAuto.StrAccYear));

            string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", strBankCode);

            //string strsql = "";
            string FLAGCRDR = "";

            

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", strBankCode);
          

            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }

            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
        
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }

            if (FLAGCRDR == "C")
            {
                Balance = (-opbal + DbAmount) - CrAmount;
            }
            else
            {
                Balance = (opbal + DbAmount) - CrAmount;
            }
            if (strBankCode == "A00043")
            {
                txtLedgerBalance.Text = (-Math.Round(Balance, 2)).ToString();
            }
            else
            {
                txtLedgerBalance.Text = Math.Round(Balance, 2).ToString();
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
                    if (!string.IsNullOrEmpty(TxtSlDate.Text))
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            if (MessageBox.Show("Please Select date with in the Login year :" + MdlAuto.StrAccYear + "", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtSlDate.Text = "";
                                return;
                            }
                        }

                        if (SW.ChkRepeatDataTwo("Tbl_ReconciliationHd", "SlDate", Convert.ToDateTime(TxtSlDate.Text).ToString("yyyy-MM-dd"), "AccountCode", TxtAccountCode.Text) == false)
                        {
                            txtCodeGen.Text = "";
                            TxtSlDate.Text = "";
                            TxtSlDate.Focus();
                        }
                        CodeGennew();
                    }

                    //string strmaxdate = "";
                    //strmaxdate = SW.SWGetMaxDate("Tbl_ReconciliationHd", "SlDate", "SUBSTRING(Codegen,1,6)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMMdd"), "", "");
                    //if (strmaxdate != "")
                    //{
                    //    if (Convert.ToDateTime(TxtSlDate.Text) < Convert.ToDateTime(strmaxdate))
                    //    {
                    //        TxtSlDate.Text = "";
                    //        MessageBox.Show("Invalid Date");
                    //    }
                    //}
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
                strmaxdate = SW.SWGetMaxDate("Tbl_ReconciliationHd", "SlDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtSlDate.Text).ToString("yyMM"), "", "");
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

        private void GrdRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //try
            //{
            //    SW.SWRowHeaderNo(GrdRecon);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            //try
            //{
            //    SW.SWRowHeaderNo(GrdRecon);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}

        }

        private void Fill()
        {
            try
            {
                dt = BL.SelectReconciliation(TxtSSlNo.Text, "TextChanged", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, txtAccCode.Text);
                GrdSRecon.Rows.Clear();

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSRecon.Rows.Add();
                    GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                    GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SlDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                    GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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

        private void txtAccName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Acct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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

        private void txtAccName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtAccName.Text == "Press F1 For Help")
                {
                    txtAccName.Text = "";
                    txtAccName.ForeColor = Color.Black;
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

        private void txtAccName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtAccName.Text.Length == 0)
                {
                    txtAccName.Text = "Press F1 For Help";
                    txtAccName.ForeColor = Color.LightGray;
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

        private void txtAccName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtAccName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void Emp()
        {
            try
            {
                if (TxtSSlNo.Text == "Press F1 For Help")
                {
                    TxtSSlNo.Text = "";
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
        private void Emp1()
        {
            try
            {
                if (TxtSSlNo.Text == "")
                {
                    TxtSSlNo.ForeColor = Color.Gray;
                    TxtSSlNo.Text = "Press F1 For Help";
                    this.TxtSSlNo.Leave += new System.EventHandler(this.TxtSSlNo_Leave);
                    this.TxtSSlNo.Enter += new System.EventHandler(this.TxtSSlNo_Enter);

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

        private void BtnEditProcess_Click(object sender, EventArgs e)
        {
            Emp();
            Fill();
            Emp1();
        }

        private void CalculateTotal()
        {
            if (TxtBalance.Text != "")
            {
                Double totreceipts, totpayments, DiffAmt = 0;
                Double Receipts, Payments;
                totreceipts = 0; totpayments = 0;

                Double EditReceipts = 0, EditPayments = 0,totEditreceipts = 0, totEditpayments = 0;

                for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                {
                    //String Date = FlxGrdRecon[i + 1, "ClearDate"].ToString();
                    if (FlxGrdRecon[i + 1, "ClearDate"] != null && FlxGrdRecon[i + 1, "ClearDate"].ToString() != "" && FlxGrdRecon[i + 1, "ClearDate"].ToString() != "" && FlxGrdRecon[i + 1, "ChkFlag"].ToString() == "1")
                    {
                        if (FlxGrdRecon[i + 1, "ClearDate"].ToString() != "01/01/0001 00:00:00")
                        {
                            if (Convert.ToString(FlxGrdRecon[i + 1, "Receipts"]) != "")
                            {
                                Receipts = Convert.ToDouble(FlxGrdRecon[i + 1, "Receipts"]);
                                totreceipts = totreceipts + Convert.ToDouble(Receipts);
                            }
                            if (Convert.ToString(FlxGrdRecon[i + 1, "Payments"]) != "")
                            {
                                Payments = Convert.ToDouble(FlxGrdRecon[i + 1, "Payments"]);
                                totpayments = totpayments + Convert.ToDouble(Payments);
                            }
                        }
                    }
                    else if (FlxGrdRecon[i + 1, "ClearDate"] != null && FlxGrdRecon[i + 1, "ClearDate"].ToString() != "" && FlxGrdRecon[i + 1, "ClearDate"].ToString() != "" && FlxGrdRecon[i + 1, "ChkFlag"].ToString() == "0")
                    {
                        if (FlxGrdRecon[i + 1, "ClearDate"].ToString() != "01/01/0001 00:00:00")
                        {
                            if (Convert.ToString(FlxGrdRecon[i + 1, "Receipts"]) != "")
                            {
                                EditReceipts = Convert.ToDouble(FlxGrdRecon[i + 1, "Receipts"]);
                                totEditreceipts = totEditreceipts + Convert.ToDouble(EditReceipts);
                            }
                            if (Convert.ToString(FlxGrdRecon[i + 1, "Payments"]) != "")
                            {
                                EditPayments = Convert.ToDouble(FlxGrdRecon[i + 1, "Payments"]);
                                totEditpayments = totEditpayments + Convert.ToDouble(EditPayments);
                            }
                        }
                    }
                }
                TxtTotalReceipts.Text = Math.Round(totreceipts,2).ToString();
                TxtTotalPayments.Text = Math.Round(totpayments,2).ToString();
                if (TxtCashinHand.Text == "") TxtCashinHand.Text = "0";
                //if()
                if (txtBalanceAsperBank.Text == "") txtBalanceAsperBank.Text = "0";
                txtBalanceAsperBank.Text = Math.Round((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text)) + Convert.ToDouble(TxtCashinHand.Text) + Math.Round(totEditpayments,2) - (Convert.ToDouble(txtReceiptPnd.Text) + Math.Round(totEditreceipts,2)), 2).ToString();
                //if (TxtBalance.Text == "") TxtBalance.Text = "0";
                // DiffAmt = Convert.ToDouble(TxtTotalPayments.Text) - Convert.ToDouble(TxtTotalReceipts.Text);
                DiffAmt = Convert.ToDouble(txtBalanceAsperBank.Text) - Convert.ToDouble(TxtBalance.Text);
                TxtDifferenceAmt.Text = Math.Round(DiffAmt,2).ToString();
            }
        }

        private void GrdRecon_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            for (int i = 0; i < FlxGrdRecon.Rows.Count; i++)
            {
                if (FlxGrdRecon[i + 1, 5] != null && FlxGrdRecon[i + 1, 9] != null && FlxGrdRecon[i + 1, 5].ToString() != "" && FlxGrdRecon[i + 1, 9].ToString() != "" && FlxGrdRecon[i + 1, "ChkFlag"].ToString() == "1")
                {
                    DateTime CheckDate = Convert.ToDateTime(FlxGrdRecon[i + 1, 5].ToString());
                    DateTime ClearanceDate = Convert.ToDateTime(FlxGrdRecon[i + 1, 9].ToString());
                    DateTime CurrentDate = Convert.ToDateTime(TxtSlDate.Text);
                    if (Convert.ToString(FlxGrdRecon[i + 1, 9]) == "01/01/1973" || Convert.ToString(FlxGrdRecon[i + 1, 9]) == "01/01/0001 00:00:00")
                    {
                        FlxGrdRecon[i + 1, 9] = "";
                    }
                    if (Convert.ToString(FlxGrdRecon[i + 1, 9]) != "")
                    {
                        if (CheckDate > ClearanceDate)
                        {
                            MessageBox.Show(" ''Clearance Date'' Should be Less Than ''Voucher Date.'' ");
                            FlxGrdRecon[i + 1, 9] = null;
                        }
                        else if (ClearanceDate > CurrentDate)
                        {
                            MessageBox.Show(" ''Clearance Date'' Should not be Greater Than ''AS On Date.'' ");
                            FlxGrdRecon[i + 1, 9] = null;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Already Adjusted");
                }
            }
            CalculateTotal();
        }

        private void FlxGrdRecon_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlxGrdRecon_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            int curRow = FlxGrdRecon.Row;
            for (int i = 0; i < FlxGrdRecon.Rows.Count - 1 ; i++)
            {
                if (FlxGrdRecon[i + 1, 5] != null && FlxGrdRecon[i + 1, 9] != null && FlxGrdRecon[i + 1, 5].ToString() != "" && FlxGrdRecon[i + 1, 9].ToString() != "" && FlxGrdRecon[i + 1, "ChkFlag"].ToString() == "1")
                {
                    DateTime CheckDate = Convert.ToDateTime(FlxGrdRecon[i+1, "ChequeDate"].ToString());
                    DateTime ClearanceDate = Convert.ToDateTime(FlxGrdRecon[i+1, 9].ToString());
                    DateTime CurrentDate = Convert.ToDateTime(TxtSlDate.Text);
                    if (Convert.ToString(FlxGrdRecon[i + 1, 9]) == "01/01/1973" || Convert.ToString(ClearanceDate) == "01/01/0001 00:00:00")
                    {
                        FlxGrdRecon[i + 1, 9] = null;
                    }
                    if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", FlxGrdRecon[i + 1, "VoucherNo"].ToString()) != "RTGS" && string.IsNullOrEmpty(SW.SWGet_Name("VoucherNo", "Tbl_BRSOpenDt", "VoucherNo", FlxGrdRecon[i + 1, "VoucherNo"].ToString())))
                    {
                        if (Convert.ToString(FlxGrdRecon[i + 1, 9]) != null)
                        {
                            if (CheckDate > ClearanceDate)
                            {
                                MessageBox.Show(" ''Clearance Date'' Should be Less Than ''Voucher Date.'' ");
                                FlxGrdRecon[i + 1, 9] = null;
                            }
                            else if (ClearanceDate > CurrentDate)
                            {
                                MessageBox.Show(" ''Clearance Date'' Should not be Greater Than ''AS On Date.'' ");
                                FlxGrdRecon[i + 1, 9] = null;
                            }
                        }
                    }
                }
            }
            //if (BtnSubmit.Text == "&Submit")
            {
                CalculateTotal();
            }

        }

        private void FlxGrdRecon_Enter(object sender, EventArgs e)
        {
            try
            {
                SubTotal();
                //CalculateTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlxGrdRecon_Leave(object sender, EventArgs e)
        {
            try
            {
                if (CurrentStatus == "")
                {
                    int curRow = FlxGrdRecon.Row;
                    for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                    {
                        if (Convert.ToString(FlxGrdRecon[curRow, 5]) != "" && Convert.ToString(FlxGrdRecon[curRow, 9]) != "" && Convert.ToString(FlxGrdRecon[curRow, 5]) != "" && Convert.ToString(FlxGrdRecon[curRow, 9]) != "" && FlxGrdRecon[curRow, "ChkFlag"].ToString() == "1")
                        {
                            DateTime CheckDate = Convert.ToDateTime(FlxGrdRecon[curRow, "ChequeDate"].ToString());
                            DateTime ClearanceDate = Convert.ToDateTime(FlxGrdRecon[curRow, 9].ToString());
                            DateTime CurrentDate = Convert.ToDateTime(TxtSlDate.Text);
                            if (Convert.ToString(FlxGrdRecon[curRow, 9]) == "01/01/1973" || Convert.ToString(ClearanceDate) == "01/01/0001 00:00:00")
                            {
                                FlxGrdRecon[curRow, 9] = null;
                            }
                            if (Convert.ToString(FlxGrdRecon[curRow, 9]) != null)
                            {
                                if (CheckDate > ClearanceDate)
                                {
                                    MessageBox.Show(" ''Clearance Date'' Should be Less Than ''Voucher Date.'' ");
                                    FlxGrdRecon[curRow, 9] = null;
                                }
                                else if (ClearanceDate > CurrentDate)
                                {
                                    MessageBox.Show(" ''Clearance Date'' Should not be Greater Than ''AS On Date.'' ");
                                    FlxGrdRecon[curRow, 9] = null;
                                }
                            }
                        }
                    }
                }
                //CalculateTotal();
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

        private void FlxGrdRecon_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectRow = FlxGrdRecon.Row;
                if (e.KeyCode == Keys.F2)
                {
                   // SW.C1RowDelete(FlxGrdRecon);
                    SW.SWRowHeaderNocomp(FlxGrdRecon);
                }
               
                else if (e.KeyCode == Keys.F1)
                {
                  //  SW.C1RowInsert(FlxGrdRecon);
                    SW.SWRowHeaderNocomp(FlxGrdRecon);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    int RowCount = FlxGrdRecon.Rows.Count;
                    //SW.SWFlexLastColRowGen(FlxGrdRecon, FlxGrdRecon.Cols.Count, 13);
                    int Row = FlxGrdRecon.RowSel + 1;
                    if (FlxGrdRecon[Row, "ChkFlag"].ToString() == "1")
                    {
                        FlxGrdRecon.Select(Row, 9);
                    }
                    else
                    {
                        return;
                    }
                    //FlxGrdRecon.Focus();

                }

                if (FlxGrdRecon.ColSel == 9)
                {
                    if (e.KeyCode == Keys.Space)
                    {

                        if (FlxGrdRecon[SelectRow, "TransactionType"].ToString() == "BP" && FlxGrdRecon[SelectRow, "ChkFlag"].ToString() == "1")
                        {
                           /* if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString()) == "RTGS")
                            {
                                MessageBox.Show("RTGS Entry : It's Not Releasable",SW.strCompanyName,MessageBoxButtons.OK);
                                return;
                            }*/
                            String VoucNo = "";
                            FlxGrdRecon[SelectRow, "ClearDate"] = Convert.ToDateTime(TxtSlDate.Text).ToString("dd/MM/yyyy");

                            VoucNo = SW.SWGet_Name("VoucherNo", "Tbl_ChequeReleaseDt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString());
                            if (VoucNo != "")
                            {
                                FlxGrdRecon[SelectRow, "ClearDate"] = Convert.ToDateTime(TxtSlDate.Text).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString()) != "RTGS" && string.IsNullOrEmpty(SW.SWGet_Name("VoucherNo", "Tbl_BRSOpenDt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString())))
                                {
                                    if (FlxGrdRecon[SelectRow, "ClearDate"] != null)
                                    {
                                        FlxGrdRecon[SelectRow, "ClearDate"] = Convert.ToDateTime(TxtSlDate.Text).ToString("dd/MM/yyyy");
                                        if (MessageBox.Show("Cheque Not Released", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                                        {
                                            FlxGrdRecon[SelectRow, "ClearDate"] = null;
                                        }
                                    }
                                }
                            }
                        }
                        else if (FlxGrdRecon[SelectRow, "ChkFlag"].ToString() == "1")
                        {
                            FlxGrdRecon[SelectRow, "ClearDate"] = Convert.ToDateTime(TxtSlDate.Text).ToString("dd/MM/yyyy");
                        }
                    }

                    if (e.KeyCode == Keys.Delete || e.KeyCode == Keys.Back)
                    {
                        /*DataTable dtRTVali = BL.SelectReconciliation(FlxGrdRecon[SelectRow, "VoucherNo"].ToString(), "UTRDetail", MdlAuto.StrAccYear, "", "", "");
                        if (dtRTVali.Rows.Count > 0)
                        {
                            MessageBox.Show("RTGS Date");
                            return;
                        }*/
                        if (FlxGrdRecon[SelectRow, "ChkFlag"].ToString() == "1")
                        {
                            FlxGrdRecon[SelectRow, "ClearDate"] = null;
                        }
                        else
                        {
                            MessageBox.Show("Voucher Already Adjusted");
                        }
                        CalculateTotal();
                        return;
                    }
                    SW.SWRowHeaderNocomp(FlxGrdRecon);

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

        private void FlxGrdRecon_ImeModeChanged(object sender, EventArgs e)
        {

        }

        private void TxtSlDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSlDate);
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

        private void TxtTotalPayments_TextChanged(object sender, EventArgs e)
        {
            if (TxtTotalPayments.Text == "") TxtTotalPayments.Text = "0";
            if (BtnSubmit.Text == "&Submit")
            {
                if (SelectPaymentData.Rows.Count > 0)
                {
                    if (SelectPaymentData.Rows[0]["Amt"].ToString() != "")
                    {
                        txtPaymentPend.Text = (Convert.ToDouble(SelectPaymentData.Rows[0]["Amt"]) - Convert.ToDouble(TxtTotalPayments.Text) - Convert.ToDouble(TxtCashinHand.Text)).ToString();
                    }
                }
            }
            else
            {
                if (SelectPaymentData.Rows.Count > 0)
                {
                    if (SelectPaymentData.Rows[0]["Amt"].ToString() != "")
                    {
                        txtPaymentPend.Text = ((Convert.ToDouble(SelectPaymentData.Rows[0]["Amt"]) + EditPaymentPend) - Convert.ToDouble(TxtTotalPayments.Text) - Convert.ToDouble(TxtCashinHand.Text)).ToString();
                    }
                }
            }
        }

        private void TxtTotalReceipts_TextChanged(object sender, EventArgs e)
        {
            if (TxtTotalReceipts.Text == "") TxtTotalReceipts.Text = "0";
            if (BtnSubmit.Text == "&Submit")
            {
                if (SelectReceiptData.Rows.Count > 0)
                {
                    if (SelectReceiptData.Rows[0]["Amt"].ToString() != "")
                    {
                        txtReceiptPnd.Text = (Convert.ToDouble(SelectReceiptData.Rows[0]["Amt"]) - Convert.ToDouble(TxtTotalReceipts.Text)).ToString();
                    }
                }
            }
            else
            {
                if (SelectReceiptData.Rows.Count > 0)
                {
                    if (SelectReceiptData.Rows[0]["Amt"].ToString() != "")
                    {
                        txtReceiptPnd.Text = ((Convert.ToDouble(SelectReceiptData.Rows[0]["Amt"]) + EditReceiptPend) - Convert.ToDouble(TxtTotalReceipts.Text)).ToString();
                    }
                }
            }
        }

        private void TxtSlDate_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (!string.IsNullOrEmpty(TxtSlDate.Text))
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        if (MessageBox.Show("Please Select date with in the Login year :" + MdlAuto.StrAccYear + "", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtSlDate.Text = "";
                            return;
                        }
                    }
                    CodeGennew();
                }
            }
        }

        private void FlxGrdRecon_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxGrdRecon.Cols["Receipts"].Editor = this.c1NumericEdit1;
            FlxGrdRecon.Cols["Payments"].Editor = this.c1NumericEdit1;
        }

        private void FlxGrdRecon_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdRecon_LeaveCell(object sender, EventArgs e)
        {
            try
            {
                if (FlxGrdRecon.ColSel == 9)
                {
                    if (CurrentStatus == "")
                    {
                        if (FlxGrdRecon.Rows.Count > 1)
                        {
                            int SelectRow = FlxGrdRecon.Row;
                            if (Convert.ToString(FlxGrdRecon[SelectRow, "VoucherNo"]) != "" && Convert.ToString(FlxGrdRecon[SelectRow, "TransactionType"]) == "BP")
                            {
                                /*if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString()) == "RTGS")
                                {
                                    MessageBox.Show("RTGS Entry : It's Not Releasable", SW.strCompanyName, MessageBoxButtons.OK);
                                    return;
                                }*/
                                String VoucNo = "";
                                if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString()) != "RTGS" && string.IsNullOrEmpty(SW.SWGet_Name("VoucherNo", "Tbl_BRSOpenDt", "VoucherNo", FlxGrdRecon[SelectRow, "VoucherNo"].ToString())))
                                {
                                    VoucNo = SW.SWGet_Name("VoucherNo", "Tbl_ChequeReleaseDt", "VoucherNo", Convert.ToString(FlxGrdRecon[SelectRow, "VoucherNo"]));
                                    if (VoucNo == "")
                                    {
                                        if (Convert.ToString(FlxGrdRecon[SelectRow, "ClearDate"]) != "")
                                        {
                                            FlxGrdRecon[SelectRow, "ClearDate"] = null;
                                            MessageBox.Show("Cheque Not Released", SW.strCompanyName, MessageBoxButtons.OK);
                                            return;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                CalculateTotal();
            }
            catch (Exception ex)
            {
               
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlRecon, e);
            base.OnKeyDown(e);

        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                int grdCount = FlxGrdRecon.Rows.Count - 1;
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    ExportData();
                    FlxGrdRecon.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
                FlxGrdRecon.Rows.Count = grdCount;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ExportData()
        {

            FlxGrdRecon.AllowMerging = AllowMergingEnum.Free;

            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon.Rows.Add();
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 7, "ChequeDate"] = "Total Receipts :";
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 7, "TransactionType"] = TxtTotalReceipts.Text;
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 7, "Receipts"] = "Total Payments :";
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 7, "Payments"] = TxtTotalPayments.Text;
            FlxGrdRecon.Cols["ChequeDate"].TextAlign = TextAlignEnum.RightCenter;
            FlxGrdRecon.Cols["Receipts"].TextAlign = TextAlignEnum.RightCenter;
            for (int i = 5; i < 8; i++)
            {
                FlxGrdRecon[FlxGrdRecon.Rows.Count - 6, i] = "Balance As Per Ledger :";
                FlxGrdRecon.Cols[i].AllowMerging = true;
                FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 6].AllowMerging = true;
                FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
            }
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 6, "Payments"] = txtLedgerBalance.Text;
            
            
            for (int i = 5; i < 8; i++)
            {
                FlxGrdRecon[FlxGrdRecon.Rows.Count - 5, i] = "Cheque issued but not cleared in Bank :";
                FlxGrdRecon.Cols[i].AllowMerging = true;
                FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 5].AllowMerging = true;
                FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
            }
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 5, "Payments"] = txtPaymentPend.Text;

            
            for (int i = 5; i < 8; i++)
            {
                FlxGrdRecon[FlxGrdRecon.Rows.Count - 4, i] = "Cheque in Hand :";
                FlxGrdRecon.Cols[i].AllowMerging = true;
                FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 4].AllowMerging = true;
                FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
            }
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 4, "Payments"] = TxtCashinHand.Text;

            
            for (int i = 5; i < 8; i++)
            {
                FlxGrdRecon[FlxGrdRecon.Rows.Count - 3, i] = "Amount Deposited But Not Credited by Bank :";
                FlxGrdRecon.Cols[i].AllowMerging = true;
                FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 3].AllowMerging = true;
                FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
            }
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 3, "Payments"] = txtReceiptPnd.Text;

            
            for (int i = 5; i < 8; i++)
            {
                FlxGrdRecon[FlxGrdRecon.Rows.Count - 2, i] = "Balance As Per Bank :";
                FlxGrdRecon.Cols[i].AllowMerging = true;
                FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 2].AllowMerging = true;
                FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
            }
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 2, "Payments"] = txtBalanceAsperBank.Text;

            
            for (int i = 5; i < 8; i++)
            {
                FlxGrdRecon[FlxGrdRecon.Rows.Count - 1, i] = "Difference :";
                FlxGrdRecon.Cols[i].AllowMerging = true;
                FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 1].AllowMerging = true;
                FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
            }
            FlxGrdRecon[FlxGrdRecon.Rows.Count - 1, "Payments"] = TxtDifferenceAmt.Text;
            
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            int grdCount = FlxGrdRecon.Rows.Count - 1;
            ExportData();
            PrintDocument pd = FlxGrdRecon.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdRecon.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog | PrintGridFlags.FitToPageWidth);
            FlxGrdRecon.Rows.Count = grdCount;
        }

        private void BtnPdfExport_Click(object sender, EventArgs e)
        {
            int grdCount = FlxGrdRecon.Rows.Count - 1;
                ExportData();
            // print the grid using the specified page/column breaks
            FlexPdfCreator pdfCreator = new FlexPdfCreator(FlxGrdRecon);
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "pdf (*.pdf)|*.pdf";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                pdfCreator.Save(sfd.FileName);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
            FlxGrdRecon.Rows.Count = grdCount;
        }


        /// <summary>
        /// FlexPdfCreator
        /// 
        /// Renders a C1FlexGrid using specified row and column breaks into a pdf file.
        /// 
        /// The row and column breaks are specified by setting the Row.UserData
        /// (or Column.UserData) to an asterisk.
        /// 
        /// </summary>
        public class FlexPdfCreator
        {
            // ** fields
            private ArrayList _images;
            private float _zoom;

            // ** ctor
            public FlexPdfCreator(C1FlexGrid flex)
            {
                // initialize zoom factor
                _zoom = 1;

                // create page images
                _images = new ArrayList();

                // initialize
                int r1, c1, r2, c2;

                // loop through columns looking for breaks
                c1 = c2 = flex.Cols.Fixed;
                for (int c = flex.Cols.Fixed; c < flex.Cols.Count; c++)
                {
                    // check if this is a column break
                    if (c == flex.Cols.Count - 1 ||
                        (flex.Cols[c].UserData != null && flex.Cols[c].UserData.ToString() == "*"))
                    {
                        // found break, column range is c1-c
                        c2 = c;

                        // loop through rows looking for breaks
                        r1 = r2 = flex.Rows.Fixed;
                        for (int r = flex.Rows.Fixed; r < flex.Rows.Count; r++)
                        {
                            // look for next row break
                            if (r == flex.Rows.Count - 1 ||
                                (flex.Rows[r].UserData != null && flex.Rows[r].UserData.ToString() == "*"))
                            {
                                // found break, row range is r1-r
                                r2 = r;

                                // create image
                                _images.Add(flex.CreateImage(r1, c1, r2, c2));

                                // update row range
                                r1 = r + 1;
                            }
                        }

                        // update column range
                        c1 = c + 1;
                    }
                }
            }

            // ** event handlers
            public void Save(string fileName)
            {
                // create new pdf document
                C1.C1Pdf.C1PdfDocument pdf = new C1.C1Pdf.C1PdfDocument();

                // add pages to document
                for (int page = 0; page < _images.Count; page++)
                {
                    DrawPageImage(pdf, page);
                }

                // done
                pdf.Save(fileName);
            }

            private void DrawPageImage(C1.C1Pdf.C1PdfDocument pdf, int index)
            {
                // get image bounds
                RectangleF rcBounds = pdf.PageRectangle;
                rcBounds.Inflate(-25, -25);

                // calculate zoom factor
                if (index == 0)
                {
                    // get size of largest image
                    SizeF szMax = Size.Empty;
                    foreach (Image page in _images)
                    {
                        szMax.Height = Math.Max(szMax.Height, page.Height);
                        szMax.Width = Math.Max(szMax.Width, page.Width);
                    }

                    // get size of page bounds
                    SizeF szPage = rcBounds.Size;

                    // calculate zoom so largest image doesn't overflow the page
                    _zoom = 1;
                    float zh = szPage.Width / szMax.Width;
                    float zv = szPage.Height / szMax.Height;
                    if (zh < 1 || zv < 1)
                        _zoom = Math.Min(zh, zv);
                }

                // draw grid image
                RectangleF rc = rcBounds;
                Image img = _images[index] as Image;
                //rc.Width = (int)(img.Width * _zoom);
                //rc.Height = (int)(img.Height * _zoom);
                if (index > 0) pdf.NewPage();
                pdf.DrawImage(img, rc);
            }
        }
        

      
    }
}
