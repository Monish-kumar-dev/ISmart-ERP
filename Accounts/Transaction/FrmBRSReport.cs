using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmBRSReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        SqlConnection con;

        DataTable DtAllocate = new DataTable();
        DataTable SelectReceiptData = new DataTable();
        DataTable SelectPaymentData = new DataTable();
        String StrAction, StrErrorResult;
        int _intIncNo;   
        DataTable dt = new DataTable();
        double Balance;

        int ChkRecon = 0;

        public FrmBRSReport()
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

        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNocomp(FlxGrdRecon);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtAccountCode.Focus();
                TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                ChkReconciled.Checked = false;
                TxtFromDate.Enabled = false;
                DTP2.Enabled = false;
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Paidacc":
                        MdlAuto.ReplaceSearch = 1;
                        SW.SWComSearch("Select distinct acccode,accname from Tbl_CashBank where account='Bank A/C'", "Paidacc", "acccode", "accname", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Account":
                        MdlAuto.ReplaceSearch = 1;
                        SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account ", "Account", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Paidacc":
                        TxtAccountCode.Text = FrmView.listvar;
                        TxtAccountName.Text = FrmView.ListSubVar;
                        FlxGrdRecon.Rows.Count = 1;
                        //calcclosingbalance();
                        break;

                    case "Account":
                        int RowCount = FlxGrdRecon.Rows.Count;
                        int select=FlxGrdRecon.Row;
                        //if ((FlxGrdRecon[] + 1) == RowCount)
                        //{
                            //if (SW.SWFlexGridCheckReapted(FlxGrdRecon, FrmView.listvar, 0))
                            //{
                            //    RowCount = FlxGrdRecon.Rows.Count;
                            //    FlxGrdRecon.Rows.Add();
                            //    FlxGrdRecon[RowCount - 1,1] = FrmView.listvar;
                            //    FlxGrdRecon[RowCount - 1,2] = FrmView.ListSubVar;
                            //    //FlxGrdRecon[RowCount - 1,3].Cells[2].Selected = true;
                            //   // GrdRecon.CurrentCell = GrdRecon.Rows[RowCount - 1].Cells[2];
                            //}
                            //else
                            //{
                            //    MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            //}
                        //}
                        //else
                        //{
                        //    if (SW.SWGridCheckReapted(GrdRecon, FrmView.listvar, 0))
                        //    {
                        //        GrdRecon.CurrentRow.Cells[0].Value = FrmView.listvar;
                        //        GrdRecon.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                        //        GrdRecon.CurrentRow.Cells[2].Selected = true;
                        //        GrdRecon.CurrentCell = GrdRecon.CurrentRow.Cells[2];
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        //    }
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
        
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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


        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Paidacc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSReport");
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
                SW.VisibleF1Hlp(TxtAccountName, LblReceivedHelp, 0);
             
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BRSReport");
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
        
        private void LoadData()
        {
            if (TxtAccountCode.Text == "" || TxtAccountName.Text == "")
            {
                MessageBox.Show("Select Account Code & Account Name", SW.strCompanyName);
                TxtAccountCode.Focus();
                return;
            }

            DataTable ds1 = new DataTable();
            dt = BL.SelectBRSRepot(TxtAccountCode.Text,TxtFromDate.Text,TxtToDate.Text,ChkRecon,MdlAuto.StrAccYear, "BtnProcess");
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
                    FlxGrdRecon[y, "ChequeNo"] = dt.Rows[i]["ChequeNo"].ToString();
                    if (dt.Rows[i]["Flag"].ToString() == "BP")
                    {
                        FlxGrdRecon[y, "PayeeName"] = SW.SWGet_Name("PayeeName", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString());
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
                    }
                    if (dt.Rows[i]["VoucherNo"].ToString().Length <= 4)
                    {
                        FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(SW.SWGet_Name("ChequeDate", "Tbl_BRSOpenDt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString())).ToString("dd/MM/yyyy");
                    }
                    FlxGrdRecon[y, "TransactionType"] = dt.Rows[i]["Flag"].ToString();
                    FlxGrdRecon[y, "AccountType"] = dt.Rows[i]["AccountType"].ToString();
                    if (Convert.ToDateTime(dt.Rows[i]["ClearDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                    {
                        FlxGrdRecon[y, "ClearDate"] = Convert.ToDateTime(dt.Rows[i]["ClearDate"]).ToString("dd/MM/yyyy");
                    }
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
                                if (SW.SWGet_Name("PaymentType", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString()) == "Cheque")
                                {
                                    VoucNo = SW.SWGet_Name("VoucherNo", "Tbl_ChequeReleaseDt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString());
                                    if (VoucNo == "")
                                    {
                                        CashinHand = Convert.ToDouble(ReceiptPaymentDT.Rows[j]["Amount"].ToString());
                                        TotalCashinHand = TotalCashinHand + CashinHand;
                                    }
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
                if (ChkReconciled.Checked == true)
                {
                    TxtCashinHand.Text = "0.00";
                }
                else
                {
                    TxtCashinHand.Text = Convert.ToString(TotalCashinHand);
                }
                calcclosingbalance();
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
                if (ChkReconciled.Checked == true)
                {
                    ChkRecon = 1;
                }
                else
                {
                    ChkRecon = 0;
                }
                LoadData();
                
                CalculateTotal();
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

            if (TxtCashinHand.Text == "") TxtCashinHand.Text = "0.00";
            if (txtBalanceAsperBank.Text == "") txtBalanceAsperBank.Text = "0.00";
            if (txtLedgerBalance.Text == "") txtLedgerBalance.Text = "0.00";
            if (TxtBalance.Text == "") TxtBalance.Text = "0.00";
            if (txtPaymentPend.Text == "") txtPaymentPend.Text = "0.00";
            if (TxtBalance.Text == "") TxtBalance.Text = "0.00";
            if (txtReceiptPnd.Text == "") txtReceiptPnd.Text = "0.00";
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

                SelectPaymentData = BL.SelectBRSAmount(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"), "P", "BRSReport", TxtAccountCode.Text);
                if (SelectPaymentData.Rows.Count > 0)
                {
                    if (SelectPaymentData.Rows[0]["Amt"].ToString() == "")
                    {
                        txtPaymentPend.Text = "0";
                    }
                    else
                    {
                        txtPaymentPend.Text = Convert.ToString(Convert.ToDouble(SelectPaymentData.Rows[0]["Amt"].ToString()) - Convert.ToDouble(TxtCashinHand.Text));
                    }
                }
                else
                {
                    txtPaymentPend.Text="0";
                }


                SelectReceiptData = new DataTable();
                SelectReceiptData = BL.SelectBRSAmount(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"), "R", "BRSReport", TxtAccountCode.Text);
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

                DataTable DtGetBank = new DataTable();
                DtGetBank = BL.SelectBRSRepot(TxtAccountCode.Text, TxtFromDate.Text, TxtToDate.Text, 0, MdlAuto.StrAccYear, "GetBankBalance");
                if (DtGetBank.Rows.Count > 0)
                {
                    txtBalanceAsperBank.Text = DtGetBank.Rows[0]["Balance"].ToString();//((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text) + Convert.ToDouble(TxtCashinHand.Text)) - Convert.ToDouble(txtReceiptPnd.Text)).ToString();
                }   
                //TxtDifferenceAmt.Text = Math.Round((Convert.ToDouble(txtBalanceAsperBank.Text))).ToString();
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
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
        
        private void FrmBRSReport_Activated(object sender, EventArgs e)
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
      
        private void CalculateTotal()
        {
           // if (TxtBalance.Text != "")
            {
                Double totreceipts, totpayments =0;
                Double Receipts, Payments;
                totreceipts = 0; totpayments = 0;

                for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                {
                    //String Date = FlxGrdRecon[i + 1, "ClearDate"].ToString();
                    //if (FlxGrdRecon[i + 1, "ClearDate"] != null && FlxGrdRecon[i + 1, "ClearDate"].ToString() != "" && FlxGrdRecon[i + 1, "ClearDate"].ToString() != "")
                    {
                        if (FlxGrdRecon[i + 1, "ClearDate"] == null || FlxGrdRecon[i + 1, "ClearDate"].ToString() != TxtToDate.Text)
                        {
                            Receipts = Convert.ToDouble(FlxGrdRecon[i + 1, "Receipts"]);
                            totreceipts = totreceipts + Convert.ToDouble(Receipts);
                            Payments = Convert.ToDouble(FlxGrdRecon[i + 1, "Payments"]);
                            totpayments = totpayments + Convert.ToDouble(Payments);
                        }
                    }
                }
                TxtTotalReceipts.Text = totreceipts.ToString();
                TxtTotalPayments.Text = totpayments.ToString();
                //if()
                if (txtBalanceAsperBank.Text == "") txtBalanceAsperBank.Text = "0";
                if (txtLedgerBalance.Text == "") txtLedgerBalance.Text = "0";
                if (txtPaymentPend.Text == "") txtPaymentPend.Text = "0";
                if (TxtCashinHand.Text == "") TxtCashinHand.Text = "0";
                if (txtReceiptPnd.Text == "") txtReceiptPnd.Text = "0";
                DataTable DtGetBank = new DataTable();
                DtGetBank = BL.SelectBRSRepot(TxtAccountCode.Text, TxtFromDate.Text, TxtToDate.Text, 0, MdlAuto.StrAccYear, "GetBankBalance");
                if (DtGetBank.Rows.Count > 0)
                {
                    txtBalanceAsperBank.Text = DtGetBank.Rows[0]["Balance"].ToString();//((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text) + Convert.ToDouble(TxtCashinHand.Text)) - Convert.ToDouble(txtReceiptPnd.Text)).ToString();
                }   
                //txtBalanceAsperBank.Text = ((Convert.ToDouble(txtLedgerBalance.Text) + Convert.ToDouble(txtPaymentPend.Text) + Convert.ToDouble(TxtCashinHand.Text)) - Convert.ToDouble(txtReceiptPnd.Text)).ToString();
                //if (TxtBalance.Text == "") TxtBalance.Text = "0";
                // DiffAmt = Convert.ToDouble(TxtTotalPayments.Text) - Convert.ToDouble(TxtTotalReceipts.Text);
                //DiffAmt = Convert.ToDouble(txtBalanceAsperBank.Text) - Convert.ToDouble(TxtBalance.Text);
                //TxtDifferenceAmt.Text = DiffAmt.ToString();
            }
        }

       private void FlxGrdRecon_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxGrdRecon.Cols["Receipts"].Editor = this.c1NumericEdit1;
            FlxGrdRecon.Cols["Payments"].Editor = this.c1NumericEdit1;
        }

       private void ChkReconciled_CheckedChanged(object sender, EventArgs e)
       {
           if (ChkReconciled.Checked == true)
           {
               TxtFromDate.Enabled = true;
               DTP2.Enabled = true;
           }
           else
           {
               TxtFromDate.Enabled = false;
               DTP2.Enabled = false;
           }
       }

       private void BtnRefresh_Click(object sender, EventArgs e)
       {
           TxtAccountCode.Clear(); TxtAccountName.Clear();
           FlxGrdRecon.Rows.Count = 1;
           TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
           }
       }

       private void BtnExport_Click(object sender, EventArgs e)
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
           FlxGrdRecon.Rows.Add();
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 8, "ChequeDate"] = "Total Receipts :";
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 8, "TransactionType"] = TxtTotalReceipts.Text;
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 8, "Receipts"] = "Total Payments :";
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 8, "Payments"] = TxtTotalPayments.Text;
           FlxGrdRecon.Cols["ChequeDate"].TextAlign = TextAlignEnum.RightCenter;
           FlxGrdRecon.Cols["Receipts"].TextAlign = TextAlignEnum.RightCenter;
           for (int i = 5; i < 8; i++)
           {
               FlxGrdRecon[FlxGrdRecon.Rows.Count - 7, i] = "Balance As Per Ledger :";
               FlxGrdRecon.Cols[i].AllowMerging = true;
               FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 7].AllowMerging = true;
               FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
           }
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 7, "Payments"] = txtLedgerBalance.Text;


           for (int i = 5; i < 8; i++)
           {
               FlxGrdRecon[FlxGrdRecon.Rows.Count - 6, i] = "Cheque issued but not cleared in Bank :";
               FlxGrdRecon.Cols[i].AllowMerging = true;
               FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 6].AllowMerging = true;
               FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
           }
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 6, "Payments"] = txtPaymentPend.Text;


           for (int i = 5; i < 8; i++)
           {
               FlxGrdRecon[FlxGrdRecon.Rows.Count - 5, i] = "Cheque in Hand :";
               FlxGrdRecon.Cols[i].AllowMerging = true;
               FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 5].AllowMerging = true;
               FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
           }
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 5, "Payments"] = TxtCashinHand.Text;


           for (int i = 5; i < 8; i++)
           {
               FlxGrdRecon[FlxGrdRecon.Rows.Count - 4, i] = "Amount Deposited But Not Credited by Bank :";
               FlxGrdRecon.Cols[i].AllowMerging = true;
               FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 4].AllowMerging = true;
               FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
           }
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 4, "Payments"] = txtReceiptPnd.Text;


           for (int i = 5; i < 8; i++)
           {
               FlxGrdRecon[FlxGrdRecon.Rows.Count - 3, i] = "Balance As Per Bank :";
               FlxGrdRecon.Cols[i].AllowMerging = true;
               FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 3].AllowMerging = true;
               FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
           }
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 3, "Payments"] = Math.Round(Convert.ToDouble(txtBalanceAsperBank.Text),2);

           for (int i = 5; i < 8; i++)
           {
               FlxGrdRecon[FlxGrdRecon.Rows.Count - 2, i] = "Difference :";
               FlxGrdRecon.Cols[i].AllowMerging = true;
               FlxGrdRecon.Rows[FlxGrdRecon.Rows.Count - 2].AllowMerging = true;
               FlxGrdRecon.Cols[i].TextAlign = TextAlignEnum.RightCenter;
           }
           FlxGrdRecon[FlxGrdRecon.Rows.Count - 2, "Payments"] = TxtDifferenceAmt.Text;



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

       private void BtnPrint_Click(object sender, EventArgs e)
       {
           //int grdCount = FlxGrdRecon.Rows.Count - 1;
           //ExportData();
           //PrintDocument pd = FlxGrdRecon.PrintParameters.PrintDocument;
           //pd.DefaultPageSettings.Landscape = true;
           //Margins m = pd.DefaultPageSettings.Margins;
           //m.Left = 25;
           //m.Right = 25;
           //m.Top = 25;
           //m.Bottom = 25;
           //FlxGrdRecon.PrintGrid("Subtotals",
           //    PrintGridFlags.ShowPreviewDialog | PrintGridFlags.FitToPageWidth);
           //FlxGrdRecon.Rows.Count = grdCount;

           dt.Rows.Clear();
           DataTable DtData = new DataTable();
           DataTable DtAllocate = new DataTable();
           string com = "BRS";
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

               DRow = DtData.NewRow();
               DRow["SlNo"] = Convert.ToString(com);
               DRow["VoucherNo"] = FlxGrdRecon[y, "VoucherNo"];
               DRow["VoucherDate"] = FlxGrdRecon[y, "VoucherDate"];
               DRow["AccountCode"] = FlxGrdRecon[y, "AccountCode"];
               DRow["AccountName"] = FlxGrdRecon[y, "AccountName"];
               DRow["ChequeNo"] = FlxGrdRecon[y, "ChequeNo"];
               if (Convert.ToString(FlxGrdRecon[y, "ChequeDate"]) == "" && FlxGrdRecon[y, "ChequeDate"] == null)
               {
                   DRow["ChequeDate"] = "";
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
           dt = BL.BRSPrintReport(com.ToString(), "", "", TxtFromDate.Text, TxtToDate.Text, TxtAccountCode.Text, TxtAccountName.Text,
           TxtBalance.Text, TxtTotalReceipts.Text, TxtTotalPayments.Text, TxtDifferenceAmt.Text, "2", SWOT_MFG.MdlAuto.StrUserName,
           (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, "Insert", "", "", txtPreviousDayBalance.Text, TxtTotalReceipts.Text, TxtTotalPayments.Text, txtLedgerBalance.Text,
           txtPaymentPend.Text, TxtCashinHand.Text, txtReceiptPnd.Text, txtBalanceAsperBank.Text, TxtDifferenceAmt.Text);

           FrmRptView Report2 = new FrmRptView("Reports//BRSPrint.rpt", ("({Tbl_BRSHd.SlNo} = '") + com + "')", "Bt", "", "", 0, "");
           Report2.Show();
       }
      
    }
}
