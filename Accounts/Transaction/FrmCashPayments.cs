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
using System.Text.RegularExpressions;

namespace SWOT_MFG
{
    public partial class FrmCashPayments : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int _intIncNo;
        string FlagG = "CP";
        Double PNetTot = 0;
        string ChkAccountCode = "";
        string ChkByTo = "";
        DataTable DtAllocateBills = new DataTable();
        DataTable dt = new DataTable();
        DataTable DtCostCenter = new DataTable();
        DataTable dtBillLoad = new DataTable();
        String CheckNo = "0";
        DataTable DtDataBills = new DataTable();
        int CurrentRow = 0;

        public FrmCashPayments()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);

            txtLocCode.ForeColor = Color.Gray;
            txtLocCode.Text = "Press F1 For Help";
            this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
            this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);
            TxtSVocherNo.ForeColor = Color.Gray;
            TxtSVocherNo.Text = "Press F1 For Help";
            this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
            this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);
            txtsAccname.ForeColor = Color.Gray;
            txtsAccname.Text = "Press F1 For Help";
            this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
            this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);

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
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        FlagG = "CP";
                        TxtVocherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtVocherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                            string strmaxdate = "";
                            strmaxdate = SW.SWGetMaxDate("Tbl_CashPaymentHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "", "");
                            if (strmaxdate.ToString() != "")
                                TxtVocherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                        }
                        txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");

                        if (MdlAuto.AccSerialNo == 0)
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            _intIncNo = SW.SWGetMaxCode1("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                        TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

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
        private void LedgerValue(string AccountCode)
        {
            txtFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txtToDt.Text).ToString("MM/dd/yyyy")) == false)
            {
                txtToDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtClosebalance.Text = "";

            DataTable dt = new DataTable();

            dt = BL.SelectLedgerValue(TxtAccountYear.Text, "AccountMonth", AccountCode, Convert.ToDateTime(txtFromDt.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtToDt.Text).ToString("MM/dd/yyyy"), "MonthWise","");
            if (dt.Rows.Count > 0)
            {
                TxtClosebalance.Text = dt.Rows[0]["Value"].ToString();
                
            }
            if (Convert.ToDouble(TxtClosebalance.Text) <= 0.00)
            {
                TxtClosebalance.BackColor = Color.Tomato;
            }
            else
            {
                TxtClosebalance.BackColor = Color.White;
            }
        }
        private void codegenew()
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == true)
                        {

                            FlagG = "CP";
                            txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                            if (MdlAuto.AccSerialNo == 0)
                            {
                                _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                _intIncNo = SW.SWGetMaxCode1("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        }
                        else
                        {
                            TxtVocherDate.Text = "";
                            MessageBox.Show("Voucher Date Should be Within the Accounting Year");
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

        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);

                SW.SWGridColor(GrdCashPayment);
                //SW.SWRowHeaderNo(GrdCashPayment);
                SW.SWGridColor(GrdSCashPayment);
                SW.SWRowHeaderNo(GrdSCashPayment);


                SW.SWGridColor(GrdSupplierPayment);
                SW.SWRowHeaderNo(GrdSupplierPayment);
                SW.SWGridColor(GrdSupplierPayment);
                SW.SWRowHeaderNo(GrdSupplierPayment);

                dtBillLoad = new DataTable();
                DtCostCenter = new DataTable();

                DtCostCenter.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtCostCenter.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtCostCenter.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterCode", typeof(string)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterName", typeof(string)));
                DtCostCenter.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtCostCenter.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtCostCenter.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtDataBills.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AgainstRef", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("CheckSelect", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AmountPaid", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("Balance", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("CrDr", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("VoucherNo2", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("DueDays", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtDataBills.Columns.Add(new DataColumn("SlNo", typeof(int)));

                Digit();
                //CodeGen();
                cmbSeriveType.Items.Clear();
                dt = BL.SelectExpenseJournal("", "ServiceTax", MdlAuto.StrAccYear, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    cmbSeriveType.Items.Add("");
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        cmbSeriveType.Items.Add(dt.Rows[i][0].ToString());
                    }
                }
                //ChkWoBill.Enabled = true;
                LblGrdF1.Visible = false;
                StrAction = "Save";
                SW.SetFunctionalrights("Accounts", "Cash Payment");
                SW.SWFormButtonStatus(this, "Save"); 
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                DTP5.Enabled = true;
                FillGrid("");

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                TxtLocationCode.Focus();
                TxtCancelReason.Enabled = false;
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
                SW.SetFunctionalrights("Accounts", "Cash Payment");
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
                ZeroValue();
                if (StrAction == "Save")
                {
                    //if (Convert.ToDouble(TxtAdvance.Text) + Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) > 19999)
                    //{
                    //    MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                    //    return;
                    //}
                    //if (Convert.ToDouble(TxtTotalDebit.Text) > 19999)
                    //{
                    //    MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                    //    return;
                    //}
                }


                if (!string.IsNullOrEmpty(Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value)))
                {
                    string SerType = Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value);
                    SerType = SW.SWGet_NameTwo("ServiceTaxAffected", "Tbl_Account", "AccCode", Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value),"AccYear",TxtAccountYear.Text);
                    if (SerType == "YES" && cmbSeriveType.Text == "")
                    {
                        MessageBox.Show("This Acccount Service Tax Mandatory", SW.strCompanyName);
                        return;
                    }

                }

                if (ChkInnerQty() == false)
                {
                    return;
                }


                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (GrdCashPayment.Rows[0].Cells[1].Value == null)
                {
                    GrdCashPayment.Rows[0].Cells[1].Value = "";
                }
                string strBillReference = SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", GrdCashPayment.Rows[0].Cells[1].Value.ToString(), "AccYear", MdlAuto.StrAccYear);
                if (strBillReference == "YES")
                {

                    if (DtDataBills.Rows.Count == 0)
                    {
                        MessageBox.Show("Bill Reference Should Not be Empty ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    else
                    {
                        double Amount = 0;
                        int intCount = DtDataBills.Rows.Count;


                        for (int i = 0; i < intCount; i++)
                        {
                            if ((DtDataBills.Rows[i][4].ToString() != null))
                            {
                                string TDS = "";
                                if (DtDataBills.Rows[i][2].ToString().Length > 2)
                                {
                                    TDS = DtDataBills.Rows[i][2].ToString().Substring(0, 3);
                                }
                                if (TDS != "TDS" && Convert.ToString(DtDataBills.Rows[i]["CheckSelect"])=="1")
                                {
                                    Amount = Amount + Convert.ToDouble(DtDataBills.Rows[i][8].ToString());
                                }
                            }
                        }

                        // Based On Client Requirement
                        //if (Convert.ToDouble(TxtRndAmt.Text) != Amount)
                        //{
                        //    MessageBox.Show("Bill Reference Amount Mismatch", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        //    return;
                        //}
                    }
                }

                if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                {
                    if (txtExciseTaxName.Text == "")
                    {
                        MessageBox.Show("Enter Excise Tax Details", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    if (txtSaleTaxName.Text == "")
                    {
                        MessageBox.Show("Enter Sales Tax Details", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                if (Convert.ToDouble(txtServiceValue.Text) > 0)
                {
                    if (txtServicetaxDescription.Text == "")
                    {
                        MessageBox.Show("Enter Service Tax Details", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                if (TxtVocherNo.Text == "")
                {
                    MessageBox.Show("Vocher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtVocherNo.Focus();
                }
                if (TxtPaidByCode.Text == "")
                {
                    MessageBox.Show("Paid By should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    TxtPaidByCode.Focus();
                }  
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        //if (SW.SWGridValidate(GrdCashPayment))
                        //{

                        //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        ChangeRecord(StrAction);
                        //    }
                        //}
                        if (SW.SWGridValidateRow(GrdCashPayment, 0))
                        {
                            //if (SW.SWGridValidateRow(GrdCostCentre, 0))
                            //{
                            if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                            if (TxtTotalCredit.Text == "") TxtTotalCredit.Text = "0.00";
                            if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                            {
                                MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                return;
                            }
                            if (StrAction == "Update")
                            {
                                if (MdlAuto.AccountEditable == 0)
                                {
                                    if (ChkMovedBills(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "CP") == false)
                                    {
                                        return;
                                    }
                                }
                                else  if (MdlAuto.AccountEditable == 1)
                                {

                                    if (ChkMovedBills(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "CP") == false)
                                    {
                                        if (SW.ChkAccountsValueUpdate(GrdCashPayment, PNetTot, ChkAccountCode, ChkByTo) == false)
                                        {
                                            MessageBox.Show("Net Total " + MdlAuto.Msgdata, SW.strCompanyName);
                                            return;
                                        }
                                    }

                                }
                            }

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


        private bool ChkMovedBills(string voucherno, string Flag)
        {
            bool Moved = true;
            DataTable DtVoucherCount = new DataTable();
            DtVoucherCount = BL.AlreadyMovedvouchers(voucherno, Flag);

            if (DtVoucherCount.Rows.Count > 0)
            {
                MessageBox.Show("This Voucher Number Already Moved to  " + "" + DtVoucherCount.Rows[0]["UIName"].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Moved = false;
            }
            else
            {
                Moved = true;
            }
            return Moved;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                SW.SetFunctionalrights("Accounts", "Cash Payment");
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                   // SW.SWCntrlsClear(this);
                   // Cleartext();
                
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                 
                    GrdCashPayment.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    ClearControl();
                    DtCostCenter.Clear();
                    DtDataBills.Clear();
                    TxtNetTot.Text = "0.0";
                    TdsEnable();
                    Cleartext();
                    SW.SWCntrlsClear(this);
                    DTP5.Enabled = true; ;
                    TxtCancelReason.Enabled = false;
                    TxtSubTotal.Text = "0.00";
                    txtServiceValue.Text = "0.00";
                    TxtAdvance.Text = "0.00";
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
                TxtSVocherNo.Clear();
                TxtsAcccode.Clear();
                txtLocCode.Clear();
                TxtVocherDate.Clear();
                TxtFrom.Clear();
                TxtTo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                txtLocCode.ForeColor = Color.Gray;
                txtLocCode.Text = "Press F1 For Help";
                this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);
                TxtSVocherNo.ForeColor = Color.Gray;
                TxtSVocherNo.Text = "Press F1 For Help";
                this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);
                txtsAccname.ForeColor = Color.Gray;
                txtsAccname.Text = "Press F1 For Help";
                this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
                this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);
                FillGrid("ShowAll");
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
                    case "CashPayment":
                        SW.SWComSearch("select distinct A.VoucherNo,A.VoucherDate,B.CostCenterName,C.LocationName from Tbl_CashPaymentHt A,Tbl_CostCenter B,Tbl_Location C WHERE A.AccountYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = B.LocationCode and A.LocationCode = C.LocationCode", "CashPayment", "A.VoucherNo", "A.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "B.CostCenterName", "Cost Center Name", "C.LocationName", "Location Name", "", "", "", "", "", "", "", 0, "");

                        //SW.SWComSearch("select distinct A.VoucherNo,VoucherDate,PaidByCode,PaidByName,AccountCode,AccountName,TotalAmount from Tbl_CashPaymentHt A,Tbl_BankPaymentDt B Where A.VoucherNo=B.VoucherNo and A.AccountYear='" + MdlAuto.StrAccYear + "'", "CashPayment", "A.VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PaidByCode", "Paid By Code", "PaidByName", "Paid By Name", "AccountCode", "Received By Code", "AccountName", "Received By Name", "TotalAmount", "Total Amount", "", 0, "");
                        break;
                    case "Paidacc":
                        SW.SWComSearch("Select Distinct a.AccCode,a.AccName from Tbl_CashBank  as a,Tbl_Account  as b,Tbl_LedgerMappingDt c  where a.acccode=b.acccode  and  isnull(inactivestatus,0)=0 and a.Account='Cash A/C' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.AccCode=c.AccCode and c.LocationAccess='" + TxtLocationCode.Text + "'", "Paidacc", "a.AccCode", "a.AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Account":
                       // SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "'", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct c.AccCode,c.AccName,c.AccHead from Tbl_LedgerMappingHd a join Tbl_LedgerMappingDt b on a.LocationCode=b.LocationAccess join Tbl_Account c on b.AccCode=c.AccCode where c.AccYear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0 and a.LocationCode='" + TxtLocationCode.Text + "'", "Account", "c.AccCode", "c.AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;

                    case "Supplier":
                        SW.SWComSearch("select distinct PartyCode,PartyName from viwBillDetails where  BalAmt>0", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CostCentre":
                        //if ((Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "SWOT" || (Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "ADMIN")
                        //{
                        //    SW.SWComSearch("select distinct A.LocationCode,B.LocationName,A.StateName from Tbl_CostCenter A,Tbl_Location B where A.LocationCode = B.LocationCode", "CostCentre", "A.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "ASC", "A.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else
                        //{
                        //    String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        //    SW.SWComSearch(StrSql, "CostCentre", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        if ((Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "SWOT" || (Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "ADMIN")
                        {
                            SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "CostCentre", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                            SW.SWComSearch(StrSql, "CostCentre", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ExciseTax":
                        if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0002' and Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='' and Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "SalesTax":
                        if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0001'and Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='' and Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ServiceTax":
                        if (Convert.ToDouble(txtServiceValue.Text) > 0)
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0003'", "ServiceTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode=''", "ServiceTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "TDSType":
                        SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDSType", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        string str = "select Distinct a.LocationCode,b.LocationName from Tbl_CashPaymentHt a,Tbl_Location b,Tbl_CashPaymentDt c  where a.LocationCode=b.LocationCode and a.VoucherNo=c.VoucherNo  and A.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                       
                        if (TxtsAcccode.Text != "")
                        {
                            str = str + "and" + " " + "c.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str, "Location", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "voucher":
                        string str2 = "select Distinct a.VoucherNo,a.VoucherDate from Tbl_CashPaymentHt a,Tbl_CashPaymentDt b where a.VoucherNo=b.voucherNo and  a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtLocCode.Text + "'";
                        }

                        if (TxtsAcccode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str2, "voucher", " a.VoucherNo", "a.VoucherDate", this, "where", "VoucherNo", "VoucherDate", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;

                    case "Accounts":
                        string str3 = "select Distinct b.AccountCode ,b.AccountName from Tbl_CashPaymentHt a,Tbl_CashPaymentDt b where a.VoucherNo=b.voucherNo and b.ByTo='By' and  a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + txtLocCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "Accounts", "b.AccountCode", "b.AccountName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "TDSAccount":
                        SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account as a,Tbl_TDSDt as b where a.acccode=b.account and   isnull(inactivestatus,0)=0 and a.AccYear='" + MdlAuto.StrAccYear + "'", "TDSAccount", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
        private void Digit()
        {
            if (TxtDiscountPer.Text == "") TxtDiscountPer.Text = "0.00";
            if (TxtDiscountAmt.Text == "") TxtDiscountAmt.Text = "0.00";
            if (TxtPackingForwardingPercent.Text == "") TxtPackingForwardingPercent.Text = "0.00";
            if (TxtPackingForwardingAmt.Text == "") TxtPackingForwardingAmt.Text = "0.00";
            if (TxtShCessPer.Text == "") TxtShCessPer.Text = "0.00";
            if (TxtShCessAmt.Text == "") TxtShCessAmt.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (txtEdPer.Text == "") txtEdPer.Text = "0.00";
            if (txtEdAmount.Text == "") txtEdAmount.Text = "0.00";
            if (TxtSTPer.Text == "") TxtSTPer.Text = "0.00";
            if (TxtSTAmt.Text == "") TxtSTAmt.Text = "0.00";
            if (TxtGrandTot.Text == "") TxtGrandTot.Text = "0.00";
            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
            if (TxtRndAmt.Text == "") TxtRndAmt.Text = "0.00";
            //if (TxtOcAmt.Text == "") TxtOcAmt.Text = "0.00";
            if (TxtOtherCharge.Text == "") TxtOtherCharge.Text = "0.00";
            if (TxtTotTax.Text == "") TxtTotTax.Text = "0.00";
            if (TxtTDSPer.Text == "") TxtTDSPer.Text = "0.00";
            if (TxtTDSAmt.Text == "") TxtTDSAmt.Text = "0.00";
            // if (txtBillDiffAmt.Text == "") txtBillDiffAmt.Text = "0.00";
            // if (TxtBillAmt.Text == "") TxtBillAmt.Text = "0.00";
            if (TxtSCAmt.Text == "") TxtSCAmt.Text = "0.00";
            // if (TxtOcAmt.Text == "") TxtOcAmt.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (txtSerTaxPer.Text == "") txtSerTaxPer.Text = "0.00";
            if (txtSerCessPer.Text == "") txtSerCessPer.Text = "0.00";
            if (txtSerShCessPer.Text == "") txtSerShCessPer.Text = "0.00";
            if (txtSerTaxAmount.Text == "") txtSerTaxAmount.Text = "0.00";
            if (txtSerCessAmount.Text == "") txtSerCessAmount.Text = "0.00";
            if (txtSerShCessAmount.Text == "") txtSerShCessAmount.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (txtServiceValue.Text == "") txtServiceValue.Text = "0.00";
            if (txtServiceTaxAmt.Text == "") txtServiceTaxAmt.Text = "0.00";
            if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
            if (txtTdsAdvance.Text == "") txtTdsAdvance.Text = "0.00";
            if (txttransporter.Text == "") txttransporter.Text = "0.00";
            if (txtMaterial.Text == "") txtMaterial.Text = "0.00";
            if (txtOthers.Text == "") txtOthers.Text = "0.00";
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (TxtAdvance.Text == "") TxtAdvance.Text = "0.00";
            if (txtAmount.Text == "") txtAmount.Text = "0.00";
            if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";


        }
        private void CalculateNetTotal()
        {
            Double NetAmt = 0.00, TotTax;
            if (StrAction != "View")
            {
                Digit();

                if (cmbSeriveType.Text != "")
                {
                    dt = BL.SelectExpenseJournal(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
                    if (txtServiceValue.Text != "")
                    {
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                            {
                                txtTaxableValuePer.Text = Math.Round(Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()),2).ToString();
                                txtTaxableValue.Text = Math.Round((Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100),2).ToString();
                            }
                            else
                            {
                                txtTaxableValuePer.Text = "0.00";
                                txtTaxableValue.Text = Math.Round((Convert.ToDouble(txtServiceValue.Text)),2).ToString();
                            }
                            if (dt.Rows[0]["Provider"].ToString() != "")
                            {
                                txtProviderPer.Text = Math.Round(Convert.ToDouble(dt.Rows[0]["Provider"].ToString()),2).ToString();
                                txtProviderValue.Text = Math.Round((Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Provider"].ToString()) / 100),2).ToString();
                            }
                            else
                            {
                                txtProviderPer.Text = "0.00";
                                txtProviderValue.Text = Math.Round((Convert.ToDouble(txtTaxableValue.Text) * 0),2).ToString();
                            }
                            if (dt.Rows[0]["Receipent"].ToString() != "")
                            {
                                txtRecipientPer.Text = Math.Round(Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()),2).ToString();
                                txtRecipientValue.Text = Math.Round((Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100),2).ToString();
                            }
                            else
                            {
                                txtRecipientPer.Text = "0.00";
                                txtRecipientValue.Text = Math.Round((Convert.ToDouble(txtTaxableValue.Text) * 0),2).ToString();
                            }

                        }
                    }
                }



                if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    ////////////
                    if (TxtDiscountPer.Text != "0.00")
                    {
                        Double DisPer = Convert.ToDouble(TxtDiscountPer.Text);
                        Double DisAmt = DisPer * ((Convert.ToDouble(TxtGrandTot.Text)) / 100);
                        TxtDiscountAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                    }
                    if (TxtPackingForwardingPercent.Text != "0.00")
                    {
                        Double PFPer = Convert.ToDouble(TxtPackingForwardingPercent.Text);
                        Double PFAmt = PFPer * ((Convert.ToDouble(TxtGrandTot.Text)) / 100);
                        TxtPackingForwardingAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                    }

                    Double SerTaxAmt = 0, SerCessAmt = 0, SerShAmt=0,Service_Taxable_value=0;
                    if (txtSerTaxPer.Text != "0.00")
                    {
                        float SerTaxper = float.Parse(txtSerTaxPer.Text);
                        if (txtServiceTaxApplicable.Text == "YES")
                        {
                            Service_Taxable_value=(Convert.ToDouble(txtProviderValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                            SerTaxAmt = SerTaxper * (Service_Taxable_value / 100);
                        }
                        else
                        {
                            Service_Taxable_value=(Convert.ToDouble(txtServiceValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                            SerTaxAmt = SerTaxper * (Service_Taxable_value / 100);
                        }
                    }
                    if (txtSerCessPer.Text != "0.00")
                    {
                        float SerCessper = float.Parse(txtSerCessPer.Text);
                        SerCessAmt = SerCessper * (Service_Taxable_value / 100);//(Convert.ToDouble(txtSerTaxAmount.Text)) / 100);
                    }

                    if (txtSerShCessPer.Text != "0.00")
                    {
                        float SerSHper = float.Parse(txtSerShCessPer.Text);
                        SerShAmt = SerSHper * (Service_Taxable_value / 100);//(Convert.ToDouble(txtSerTaxAmount.Text)) / 100);
                    }

                    if (ChkRoundServiceTax.Checked == true)
                    {
                        txtSerTaxAmount.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                        txtSerCessAmount.Text = STCOM.STRndFormatNo(SerCessAmt, 0).ToString();
                        txtSerShCessAmount.Text = STCOM.STRndFormatNo(SerShAmt, 0).ToString();
                    }
                    else
                    {
                        txtSerTaxAmount.Text = STCOM.STRndFormatNo(SerTaxAmt, 2).ToString();
                        txtSerCessAmount.Text = STCOM.STRndFormatNo(SerCessAmt, 2).ToString();
                        txtSerShCessAmount.Text = STCOM.STRndFormatNo(SerShAmt, 2).ToString();
                    }

                    if (txtEdPer.Text != "0.00")
                    {
                        float EdPer = float.Parse(txtEdPer.Text);
                        Double EdAmt = 0;
                        EdAmt = EdPer * ((Convert.ToDouble(TxtSubTotal.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);

                        txtEdAmount.Text = STCOM.STRndFormatNo(EdAmt, 0).ToString();
                    }
                    if (TxtCessPer.Text != "0.00")
                    {
                        float Cessper = float.Parse(TxtCessPer.Text);
                        Double CessAmt = Cessper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                        TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 0).ToString();
                    }

                    if (TxtShCessPer.Text != "0.00")
                    {
                        float SHper = float.Parse(TxtShCessPer.Text);
                        Double ShAmt = SHper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                        TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 0).ToString();
                    }

                    if (TxtSTPer.Text != "0.00")
                    {
                        float TaxPer = float.Parse(TxtSTPer.Text);
                        Double TaxAmt = 0;
                        if (ChkServiceValue.Checked == true)
                        {
                            TaxAmt = TaxPer * ((Convert.ToDouble(txtServiceValue.Text)) / 100);
                            TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                        }
                        else
                        {
                            TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                        }
                    }

                    if (cmbSeriveType.Text == "TRANSPORTATION")
                    {
                        txttransporter.Text = Math.Round((Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)),2).ToString();
                    }
                    else
                    {
                        txttransporter.Text = "0.00";
                    }
                    if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                    {
                        txtMaterial.Text = Math.Round((((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text))),2).ToString();
                    }
                    else
                    {
                        txtMaterial.Text = "0.00";
                    }
                    if (Convert.ToDouble(TxtAdvance.Text) > 0)
                    {
                        txtOthers.Text = Math.Round(Convert.ToDouble(TxtAdvance.Text),2).ToString();
                    }
                    if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                    {
                        if (cmbtds.Text == "")
                        {
                            cmbtds.Text = "NO";
                        }
                    }
                    if (Convert.ToDouble(txtServiceValue.Text) > 0)
                    {
                        if (cmbtds.Text == "")
                        {
                            cmbtds.Text = "YES";
                        }
                    }


                    txtTdsValue.Text = Math.Round(((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)),2).ToString();
                    if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                    {
                        txtTdsValue.Text = Math.Round((((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTds30kvalue.Text)),2).ToString();
                    }
                    if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                    {
                        txtTdsValue.Text = Math.Round((((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTdsAdvance.Text)),2).ToString();
                    }
                    if (Convert.ToDouble(txttransporter.Text) > 0)
                    {
                        txtTdsValue.Text = Math.Round((((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txttransporter.Text)),2).ToString();
                    }
                    if (Convert.ToDouble(txtMaterial.Text) > 0)
                    {
                        txtTdsValue.Text = Math.Round((((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtMaterial.Text)),2).ToString();
                    }
                    if (Convert.ToDouble(txtOthers.Text) > 0)
                    {
                        txtTdsValue.Text = Math.Round((((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtOthers.Text)), 2).ToString();
                    }


                    if ((TxtTDSPer.Text != "0.00") && (TxtTDSPer.Text != ""))
                    {
                        //if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                        //{
                        if (ChkTdsWithoutservice.Checked == true)
                        {
                            txtServiceTaxAmt.Text = Math.Round((Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)),2).ToString();
                            //TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - (Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text))) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                        }
                        else
                        {
                            txtServiceTaxAmt.Text = "0.00";
                            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                        }

                        //}
                        //else if (CmbPurBillType.Text == "1st Stage Dealer")
                        //{
                        //    TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                        //}
                        //else if (CmbPurBillType.Text == "2nd Stage Dealer")
                        //{
                        //    TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                        //}                       
                    }



                    //if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                    //{

                    ///  NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text);
                    NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text);
                    TxtNetTot.Text = NetAmt.ToString();


                    TxtNetTot.Text = NetAmt.ToString();
                    TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text));
                    TxtTotTax.Text = TotTax.ToString();

                    if (ChkRndAmt.Checked == true)
                    {
                        TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    }
                    else
                    {
                        TxtRndAmt.Text = NetAmt.ToString();
                    }

                    if (ChkRoundTax.Checked == true)
                    {
                        TxtTotTax.Text = STCOM.STRndFormatNo(TotTax, 0).ToString();
                    }
                    else
                    {
                        TxtTotTax.Text = TotTax.ToString();
                    }

                }
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "CashPayment":
                        TxtSVocherNo.Text = FrmView.listvar;
                        break;

                    case "Paidacc":
                        TxtPaidByCode.Text = FrmView.listvar;
                        TxtPaidByName.Text = FrmView.ListSubVar;
                        LedgerValue(TxtPaidByCode.Text);
                        GrdCashPayment.Focus();
                        if (GrdCashPayment.Rows.Count > 1)
                        {
                            for (int i = 0; i < GrdCashPayment.Rows.Count; i++)
                            {
                                if (Convert.ToString(GrdCashPayment.Rows[i].Cells[0].Value) == "TO")
                                {
                                    if (Convert.ToString(GrdCashPayment.Rows[i].Cells[1].Value) != TxtPaidByCode.Text)
                                    {
                                        GrdCashPayment.Rows.Remove(GrdCashPayment.Rows[i]);
                                    }

                                }                                          
                            }
                        }


                        break;

                    case "CostCentre":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;

                        break;

                    case "TDSAccount":
                        txtTdsAccCode.Text = FrmView.listvar;
                        txtTdsAccName.Text = FrmView.ListSubVar;
                        break;

                    case "Account":
                        int intCount = DtDataBills.Rows.Count;
                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                        int RowCount = GrdCashPayment.RowCount;
                        if ((GrdCashPayment.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdCashPayment, FrmView.listvar, 1))
                            {
                                RowCount = GrdCashPayment.RowCount;
                                GrdCashPayment.Rows.Add();
                                GrdCashPayment.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdCashPayment.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;

                                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    GrdCashPayment.CurrentRow.Cells[3].Selected = true;
                                    GrdCashPayment.CurrentCell = GrdCashPayment.CurrentRow.Cells[3];
                                }
                                else
                                {
                                    GrdCashPayment.CurrentRow.Cells[4].Selected = true;
                                    GrdCashPayment.CurrentCell = GrdCashPayment.CurrentRow.Cells[4];
                                }
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdCashPayment, FrmView.listvar, 1))
                            {
                                GrdCashPayment.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdCashPayment.CurrentRow.Cells[2].Value = FrmView.ListSubVar;

                                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    GrdCashPayment.CurrentRow.Cells[3].Selected = true;
                                    GrdCashPayment.CurrentCell = GrdCashPayment.CurrentRow.Cells[3];
                                }
                                else
                                {
                                    GrdCashPayment.CurrentRow.Cells[4].Selected = true;
                                    GrdCashPayment.CurrentCell = GrdCashPayment.CurrentRow.Cells[4];
                                }
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value)))
                        {
                            AutoFillTDSValue(Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value));
                            AutoFillServiceValue(Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value));
                        }

                        break;

                    case "ExciseTax":
                        txtExcisetaxCode.Text = FrmView.listvar;
                        txtExciseTaxName.Text = FrmView.ListSubVar;
                        dt = BL.SelectExpenseJournal(txtExcisetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["SPercentage1"].ToString() != "")
                            {
                                txtEdPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                txtLedgeCodeExcise.Text = dt.Rows[0]["AccCode1"].ToString();
                                txtLedgeNameExcise.Text = dt.Rows[0]["SDescription1"].ToString();

                            }
                            if (dt.Rows[0]["SPercentage2"].ToString() != "")
                            {
                                TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                                txtLedgeCodeCess.Text = dt.Rows[0]["AccCode2"].ToString();
                                txtLedgeNameCess.Text = dt.Rows[0]["SDescription2"].ToString();
                            }
                            if (dt.Rows[0]["SPercentage3"].ToString() != "")
                            {
                                TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                                txtLedgeCodeShCess.Text = dt.Rows[0]["AccCode3"].ToString();
                                txtLedgeNameShCess.Text = dt.Rows[0]["SDescription3"].ToString();
                            }
                            CalculateNetTotal();
                        }

                        break;
                    case "SalesTax":
                        txtSaleTaxCode.Text = FrmView.listvar;
                        txtSaleTaxName.Text = FrmView.ListSubVar;

                        dt = BL.SelectExpenseJournal(txtSaleTaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["SPercentage1"].ToString() != "")
                            {
                                TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                txtLedgeCodeSaleTax.Text = dt.Rows[0]["AccCode1"].ToString();
                                txtLedgeNameSaleTax.Text = dt.Rows[0]["SDescription1"].ToString();

                            }
                            CalculateNetTotal();
                        }

                        break;

                    case "ServiceTax":
                        txtServicetaxCode.Text = FrmView.listvar;
                        txtServicetaxDescription.Text = FrmView.ListSubVar;
                        dt = BL.SelectExpenseJournal(txtServicetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["SPercentage1"].ToString() != "")
                            {
                                txtSerTaxPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                txtLedgerCodeSertax.Text = dt.Rows[0]["AccCode1"].ToString();
                                txtLedgerNameSertax.Text = dt.Rows[0]["SDescription1"].ToString();

                            }
                            if (dt.Rows[0]["SPercentage2"].ToString() != "")
                            {
                                txtSerCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                                txtLedgerCodeSerCess.Text = dt.Rows[0]["AccCode2"].ToString();
                                txtLedgerNameSerCess.Text = dt.Rows[0]["SDescription2"].ToString();
                            }
                            if (dt.Rows[0]["SPercentage3"].ToString() != "")
                            {
                                txtSerShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                                txtLedgerCodeSerShCess.Text = dt.Rows[0]["AccCode3"].ToString();
                                txtLedgerNameSerShCess.Text = dt.Rows[0]["SDescription3"].ToString();
                            }
                            CalculateNetTotal();
                        }
                        break;
                    case "TDSType":
                        txtTdsTypeCode.Text = FrmView.listvar;
                        txtTdsTypeName.Text = FrmView.ListSubVar;
                        txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text)).ToString();
                        if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                        }
                        if (Convert.ToDouble(txttransporter.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txttransporter.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtMaterial.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtMaterial.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtOthers.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtOthers.Text)).ToString();
                        }
                        if (GrdCashPayment.Rows[0].Cells[0].Value == null)
                        {
                            GrdCashPayment.Rows[0].Cells[0].Value = "";
                        }
                        dt = BL.SelectExpenseJournal(GrdCashPayment.Rows[0].Cells[0].Value.ToString(), "Company", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {

                            if (dt.Rows[0]["Company"].ToString() != "")
                            {
                                if (dt.Rows[0]["Company"].ToString() == "Company")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {
                                        TxtTDSPer.Text = dt1.Rows[0]["Company"].ToString();
                                        txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                        txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);
                                    }

                                }
                                else if (dt.Rows[0]["Company"].ToString() == "Firm")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {

                                        TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                        txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                        txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);
                                    }

                                }
                                else if (dt.Rows[0]["Company"].ToString() == "Individual")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {
                                        TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                        txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                        txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);

                                    }

                                }
                            }

                        }
                        //TxtTDSPer.Text = "2";
                        CalculateNetTotal();
                        break;
                    case "Accounts":

                        TxtsAcccode.Text = FrmView.listvar;
                        txtsAccname.Text = FrmView.ListSubVar;
                        break;

                    case "voucher":

                        TxtSVocherNo.Text = FrmView.listvar;
                        TxtVoucherDate.Text = FrmView.ListSubVar;
                        break;
                    case "Location":
                        txtLocCode.Text = FrmView.listvar;
                        TxtSLocationName.Text = FrmView.ListSubVar;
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
                    codegenew();
                    StrFlagtype = "Insert";
                    DeleteTable();
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    DeleteTable();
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
                    FlagG = "CP";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                }       
                
                
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text; //+ "/" + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ByTo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Debit", typeof(string)));
                DtData.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtData.Columns.Add(new DataColumn("Narration", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

                for (int i = 0; i < GrdCashPayment.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["VoucherNo"] = Convert.ToString(com);
                    DRow["ByTo"] = Convert.ToString(GrdCashPayment.Rows[i].Cells[0].Value);
                    DRow["AccountCode"] = Convert.ToString(GrdCashPayment.Rows[i].Cells[1].Value);
                    DRow["AccountName"] = Convert.ToString(GrdCashPayment.Rows[i].Cells[2].Value);
                    DRow["Debit"] = Convert.ToString(GrdCashPayment.Rows[i].Cells[3].Value);
                    DRow["Credit"] = Convert.ToString(GrdCashPayment.Rows[i].Cells[4].Value);
                    DRow["Narration"] = Convert.ToString(GrdCashPayment.Rows[i].Cells[7].Value);
                    DRow["LocationCode"] = TxtLocationCode.Text;
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                String AccPayee;
                if (Convert.ToString(ChkAccPayee.Checked) == "True")
                {
                    AccPayee = "1";
                }
                else
                {
                    AccPayee = "0";
                }
                String RndAmt, RndTax, RndEd, RndServiceTax, RndTDS, InputEligibleST, InputEligibleTax, InputEligibleED, RndTDSWithout, FormReceivedDt, ServiceValue;
                if (ChkRndAmt.Checked == true)
                {
                    RndAmt = "1";
                }
                else
                {
                    RndAmt = "0";
                }
                if (ChkServiceValue.Checked == true)
                {
                    ServiceValue = "1";
                }
                else
                {
                    ServiceValue = "0";
                }
                if (ChkRoundTax.Checked == true)
                {
                    RndTax = "1";
                }
                else
                {
                    RndTax = "0";
                }
                if (ChkRndED.Checked == true)
                {
                    RndEd = "1";
                }
                else
                {
                    RndEd = "0";
                }
                if (ChkTDSRnd.Checked == true)
                {
                    RndTDS = "1";
                }
                else
                {
                    RndTDS = "0";
                }
                if (ChkServiceEligible.Checked == true)
                {
                    InputEligibleST = "1";
                }
                else
                {
                    InputEligibleST = "0";
                }

                if (ChkTdsWithoutservice.Checked == true)
                {
                    RndTDSWithout = "1";
                }
                else
                {
                    RndTDSWithout = "0";
                }

                //int FormReceived = 0;

                if (ChkFormReceived.Checked == true)
                {
                    FormReceivedDt = "1";
                }
                else
                {
                    FormReceivedDt = "0";
                }
                if (ChkRoundServiceTax.Checked == true)
                {
                    RndServiceTax = "1";
                }
                else
                {
                    RndServiceTax = "0";
                }
                if (chkSaleTaxEligible.Checked == true)
                {
                    InputEligibleTax = "1";
                }
                else
                {
                    InputEligibleTax = "0";
                }

                if (ChkEdEligible.Checked == true)
                {
                    InputEligibleED = "1";
                }
                else
                {
                    InputEligibleED = "0";
                }
                String Cancel = "";
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }



                DataTable DtAllocateBills = new DataTable();

                DtAllocateBills = DtDataBills;



                dt = BL.CashPayments(com.ToString(), TxtVocherDate.Text, TxtAccountYear.Text, TxtPaidByCode.Text, TxtPaidByName.Text, TxtTotalAmount.Text, TxtAmountWords.Text, TxtVocherNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName,
                 Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), DtAllocate, FlagType, txtCodeGen.Text, FlagG, txtPayeeName.Text, AccPayee, Cancel, TxtCancelReason.Text, CmbPaymentType.Text, TxtDDChequeNo.Text, TxtBillDate.Text, txtNarration.Text,
                 DtAllocateBills, TxtLocationCode.Text, TxtSubTotal.Text, txtServiceValue.Text, TxtAdvance.Text, cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text, txtRecipientValue.Text,
                 CmbSTType.Text, txtServicetaxCode.Text, txtServicetaxDescription.Text, txtSerTaxPer.Text, txtServiceTaxAmt.Text, txtSerCessPer.Text, txtSerCessAmount.Text, txtSerShCessPer.Text, txtSerShCessAmount.Text, RndServiceTax, InputEligibleST, txtLedgerCodeSertax.Text,
                 txtLedgerNameSertax.Text, txtLedgerCodeSerCess.Text, txtLedgerNameSerCess.Text, txtLedgerCodeSerShCess.Text, txtLedgerNameSerShCess.Text, txtExcisetaxCode.Text, txtExciseTaxName.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text,
                 TxtShCessAmt.Text, RndEd, InputEligibleED, txtLedgeCodeExcise.Text, txtLedgeNameExcise.Text, txtLedgeCodeCess.Text, txtLedgeNameCess.Text, txtLedgeCodeShCess.Text,
                txtLedgeNameShCess.Text, CmbSTType.Text, txtSaleTaxCode.Text, txtSaleTaxName.Text, TxtSTPer.Text, TxtSTAmt.Text, CmbBillType.Text, TxtFormRecvDt.Text, RndTax, FormReceivedDt, InputEligibleTax, ServiceValue, txtLedgeCodeSaleTax.Text, txtLedgeNameSaleTax.Text,
                 TxtPackingForwardingPercent.Text, TxtPackingForwardingAmt.Text, TxtTotTax.Text, TxtOtherCharge.Text, TxtFreight.Text, TxtDiscountPer.Text, TxtDiscountAmt.Text, TxtGrandTot.Text, TxtNetTot.Text, RndAmt, TxtRndAmt.Text, cmbtds.Text, txtTdsTypeCode.Text,
                 txtTdsTypeName.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTdsValue.Text, txtTdsAccCode.Text, txtTdsAccName.Text, RndTDS, RndTDSWithout, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtServiceTaxAmt.Text, DtCostCenter);



                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "CP", "Delete");
                string Narration;
                int j = 0;
                string CreditAccount = "0";
                string DebitAccount = "0";
                string DebitAccountName = "";
                string CreditAccountName = "";
                if (ChkCancel.Checked == false)
                {
                    for (int i = 0; i < GrdCashPayment.RowCount - 1; i++)
                    {
                        string ByTo = GrdCashPayment.Rows[i].Cells[0].Value.ToString();
                        string AccCode = GrdCashPayment.Rows[i].Cells[1].Value.ToString();
                        string Debit = GrdCashPayment.Rows[i].Cells[3].Value.ToString();
                        string Credit = GrdCashPayment.Rows[i].Cells[4].Value.ToString();

                        for (j = 0; j <= GrdCashPayment.Rows.Count - 1; j++)
                        {
                            if (CreditAccount == "0")
                            {
                                if (GrdCashPayment.Rows[j].Cells[0].Value.ToString() == "TO")
                                {
                                    CreditAccount = GrdCashPayment.Rows[j].Cells[1].Value.ToString();
                                    CreditAccountName = GrdCashPayment.Rows[j].Cells[2].Value.ToString();
                                }
                            }
                        }
                        for (j = 0; j <= GrdCashPayment.RowCount - 1; j++)
                        {
                            if (DebitAccount == "0")
                            {
                                if (Convert.ToString(GrdCashPayment.Rows[j].Cells[0].Value) == "BY")
                                {
                                    DebitAccount = GrdCashPayment.Rows[j].Cells[1].Value.ToString();
                                    DebitAccountName = GrdCashPayment.Rows[j].Cells[2].Value.ToString();
                                }
                            }
                        }


                        string salHead = "";
                        string AccountCode = Convert.ToString(GrdCashPayment.Rows[i].Cells[1].Value);
                        Double DrEntry = Convert.ToDouble(GrdCashPayment.Rows[i].Cells[3].Value);
                        if (i == 0)
                        {
                            salHead = AccountCode;
                        }
                        Narration = txtNarration.Text;
                        DataTable dtTrans = new DataTable();

                        if (ByTo == "BY")
                        {
                            dtTrans = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "CP", "BY", TxtAccountYear.Text, "", TxtVocherDate.Text, "0", salHead, "", "", "Insert", "");

                        }
                        if (ByTo == "TO")
                        {
                            dtTrans = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "CP", "BY", TxtAccountYear.Text, "", TxtVocherDate.Text, "0", salHead, "", "", "Insert", "");

                        }

                    }
                }
                else
                {
                    DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "CP", "Delete");
                }




                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text);
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Cleartext();
                    GrdCashPayment.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    ClearControl();
                    DtCostCenter.Clear();
                    DtDataBills.Clear();
                    TxtNetTot.Text = "0.0";
                    TdsEnable();
                    SW.SWCntrlsClear(this);
                    DTP5.Enabled = true; ;

                    if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report2 = new FrmRptView("Reports//CashPayment.rpt", ("({Tbl_CashPaymentHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        Report2.Show();
                    }
                   // SW.SWCntrlsClear(this);
                   
                    SW.SetFunctionalrights("Accounts", "Cash Payment");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                  
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtPaidByCode.Focus();
                    TxtCancelReason.Enabled = false;
                    TxtSubTotal.Text = "0.00";
                    txtServiceValue.Text = "0.00";
                    TxtAdvance.Text = "0.00";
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

        public void DisplayDtTable(String VocheNo, String Type)
        {
            try
            {
                GrdCashPayment.Rows.Clear();
                //string VocherNo = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value);
                //String LocationCode = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[10].Value);
                dt = new DataTable();
                dt = BL.SelectCashPayments(VocheNo, Type, "", "", "", "", TxtLocationCode.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdCashPayment.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCashPayment.Rows.Add();
                        GrdCashPayment.Rows[i].Cells[0].Value = dt.Rows[i]["ByTo"].ToString();
                        GrdCashPayment.Rows[i].Cells[1].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdCashPayment.Rows[i].Cells[2].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdCashPayment.Rows[i].Cells[3].Value = dt.Rows[i]["Debit"].ToString();
                        GrdCashPayment.Rows[i].Cells[4].Value = dt.Rows[i]["Credit"].ToString();
                        GrdCashPayment.Rows[i].Cells[7].Value = dt.Rows[i]["Narration"].ToString();
                    }
                }
                SubTotal();
                //CallSubTotal();
                AccountTotalCal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String VocheNo, String Type)
        {
            try
            {
                //string VoucherNo = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value);
                //String LocationCode = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[10].Value);
                DataTable dtHeader = new DataTable();
                dtHeader = BL.SelectCashPayments(VocheNo, "SelectHd", "", "", "", "", TxtLocationCode.Text);
                if (dtHeader.Rows.Count > 0)
                {
                    TxtVocherDate.Text = Convert.ToDateTime(dtHeader.Rows[0]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = dtHeader.Rows[0]["AccountYear"].ToString();
                    TxtPaidByCode.Text = dtHeader.Rows[0]["PaidByCode"].ToString();
                    TxtPaidByName.Text = dtHeader.Rows[0]["PaidByName"].ToString();
                    LedgerValue(TxtPaidByCode.Text);
                    //TxtBillDate.Text = Convert.ToDateTime(dtHeader.Rows[0]["ChequeDate"].ToString()).ToString("dd/MM/yyyy");                   
                    txtNarration.Text = dtHeader.Rows[0]["Narration"].ToString();
                    txtPayeeName.Text = dtHeader.Rows[0]["PayeeName"].ToString();
                    CmbPaymentType.Text = dtHeader.Rows[0]["PaymentType"].ToString();
                    TxtDDChequeNo.Text = dtHeader.Rows[0]["DDChequeNo"].ToString();
                    if (dtHeader.Rows[0]["AccPayee"].ToString() == "1")
                    {
                        ChkAccPayee.Checked = true;
                    }
                    else
                    {
                        ChkAccPayee.Checked = false;
                    }
                    TxtTotalAmount.Text = dtHeader.Rows[0]["TotalAmount"].ToString();
                    TxtAmountWords.Text = dtHeader.Rows[0]["AmountInWords"].ToString();
                    if (dtHeader.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = dtHeader.Rows[0]["CancelReason"].ToString();
                    TxtLocationCode.Text = dtHeader.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtSubTotal.Text = dtHeader.Rows[0]["GoodsValue"].ToString();
                    txtServiceValue.Text = dtHeader.Rows[0]["ServiceValue"].ToString();
                    TxtAdvance.Text = dtHeader.Rows[0]["AdvanceValue"].ToString();
                    cmbSeriveType.Text = dtHeader.Rows[0]["ServiceType"].ToString();
                    txtTaxableValuePer.Text = dtHeader.Rows[0]["TaxableValuePer"].ToString();
                    txtTaxableValue.Text = dtHeader.Rows[0]["TaxableValueAmount"].ToString();
                    txtProviderPer.Text = dtHeader.Rows[0]["ProviderPer"].ToString();
                    txtProviderValue.Text = dtHeader.Rows[0]["ProviderAmount"].ToString();
                    txtRecipientPer.Text = dtHeader.Rows[0]["RecipientPer"].ToString();
                    txtRecipientValue.Text = dtHeader.Rows[0]["RecipientAmount"].ToString();
                    CmbSTType.Text = dtHeader.Rows[0]["ServiceTax"].ToString();
                    txtServicetaxCode.Text = dtHeader.Rows[0]["STDescriptionCode"].ToString();
                    txtServicetaxDescription.Text = dtHeader.Rows[0]["STDescriptionName"].ToString();
                    txtSerTaxPer.Text = dtHeader.Rows[0]["ServiceTaxPer"].ToString();
                    txtServiceTaxAmt.Text = dtHeader.Rows[0]["ServiceTaxAmount"].ToString();
                    txtSerCessPer.Text = dtHeader.Rows[0]["STCessPer"].ToString();
                    txtSerCessAmount.Text = dtHeader.Rows[0]["STCessAmount"].ToString();
                    txtSerShCessPer.Text = dtHeader.Rows[0]["STSHCessPer"].ToString();
                    txtSerShCessAmount.Text = dtHeader.Rows[0]["STSHCessAmount"].ToString();
                    if (dtHeader.Rows[0]["ChkSTRountAmt"].ToString() == "1")
                    {
                        ChkRoundServiceTax.Checked = true;
                    }
                    else
                    {
                        ChkRoundServiceTax.Checked = false;
                    }
                    if (dtHeader.Rows[0]["ChkSTInputEligible"].ToString() == "1")
                    {
                        ChkServiceEligible.Checked = true;
                    }
                    else
                    {
                        ChkServiceEligible.Checked = false;
                    }
                    txtLedgerCodeSertax.Text = dtHeader.Rows[0]["SerTaxLedgerCode"].ToString();
                    txtLedgerNameSertax.Text = dtHeader.Rows[0]["SerTaxLedgerName"].ToString();
                    txtLedgerCodeSerCess.Text = dtHeader.Rows[0]["SerTaxCessLedgerCode"].ToString();
                    txtLedgerNameSerCess.Text = dtHeader.Rows[0]["SerTaxCessLedgerName"].ToString();
                    txtLedgerCodeSerShCess.Text = dtHeader.Rows[0]["SerTaxSHCessLedgerCode"].ToString();
                    txtLedgerNameSerShCess.Text = dtHeader.Rows[0]["SerTaxSHCessLedgerName"].ToString();
                    txtExcisetaxCode.Text = dtHeader.Rows[0]["EDDescriptionCode"].ToString();
                    txtExciseTaxName.Text = dtHeader.Rows[0]["EDDescriptionName"].ToString();
                    txtEdPer.Text = dtHeader.Rows[0]["EDTaxPer"].ToString();
                    txtEdAmount.Text = dtHeader.Rows[0]["EDTaxAmount"].ToString();
                    TxtCessPer.Text = dtHeader.Rows[0]["EDCessPer"].ToString();
                    TxtCessAmt.Text = dtHeader.Rows[0]["EDCessAmount"].ToString();
                    TxtShCessPer.Text = dtHeader.Rows[0]["EDSHCessPer"].ToString();
                    TxtShCessAmt.Text = dtHeader.Rows[0]["EDSHCessAmt"].ToString();
                    if (dtHeader.Rows[0]["ChkRoundED"].ToString() == "1")
                    {
                        ChkRndED.Checked = true;
                    }
                    else
                    {
                        ChkRndED.Checked = false;
                    }
                    if (dtHeader.Rows[0]["ChkInputEligibleED"].ToString() == "1")
                    {
                        ChkEdEligible.Checked = true;
                    }
                    else
                    {
                        ChkEdEligible.Checked = false;
                    }
                    txtLedgeCodeExcise.Text = dtHeader.Rows[0]["EDLedgerCode"].ToString();
                    txtLedgeNameExcise.Text = dtHeader.Rows[0]["EDLedgerName"].ToString();
                    txtLedgeCodeCess.Text = dtHeader.Rows[0]["EDCessLedgerCode"].ToString();
                    txtLedgeNameCess.Text = dtHeader.Rows[0]["EDCessLedgerName"].ToString();
                    txtLedgeCodeShCess.Text = dtHeader.Rows[0]["EDSHCessLedgerCode"].ToString();
                    txtLedgeNameShCess.Text = dtHeader.Rows[0]["EDSHCessLedgerName"].ToString();
                    CmbSTType.Text = dtHeader.Rows[0]["TaxType"].ToString();
                    txtSaleTaxCode.Text = dtHeader.Rows[0]["TaxDescriptionCode"].ToString();
                    txtSaleTaxName.Text = dtHeader.Rows[0]["TaxDescriptionName"].ToString();
                    TxtSTPer.Text = dtHeader.Rows[0]["SalesTaxPer"].ToString();
                    TxtSTAmt.Text = dtHeader.Rows[0]["SalesTaxAmount"].ToString();
                    CmbBillType.Text = dtHeader.Rows[0]["BillType"].ToString();
                    if (Convert.ToString(dtHeader.Rows[0]["FormReceivedDate"]) == "")
                    {
                        TxtFormRecvDt.Text = "";
                    }
                    else
                    {
                        TxtFormRecvDt.Text = Convert.ToDateTime(dtHeader.Rows[0]["FormReceivedDate"]).ToString("dd/MM/yyyy");
                    }
                    if (dtHeader.Rows[0]["ChkRoundTax"].ToString() == "1")
                    {
                        ChkRoundTax.Checked = true;
                    }
                    else
                    {
                        ChkRoundTax.Checked = false;
                    }
                    if (dtHeader.Rows[0]["ChkFormReceived"].ToString() == "1")
                    {
                        ChkFormReceived.Checked = true;
                    }
                    else
                    {
                        ChkFormReceived.Checked = false;
                    }
                    if (dtHeader.Rows[0]["ChkTaxInputEligible"].ToString() == "1")
                    {
                        chkSaleTaxEligible.Checked = true;
                    }
                    else
                    {
                        chkSaleTaxEligible.Checked = false;
                    }
                    if (dtHeader.Rows[0]["ChkServicevalueBased"].ToString() == "1")
                    {
                        ChkServiceValue.Checked = true;
                    }
                    else
                    {
                        ChkServiceValue.Checked = false;
                    }
                    txtLedgeCodeSaleTax.Text = dtHeader.Rows[0]["SalesLedgerCode"].ToString();
                    txtLedgeNameSaleTax.Text = dtHeader.Rows[0]["SalesLedgerName"].ToString();
                    TxtPackingForwardingPercent.Text = dtHeader.Rows[0]["PackingPer"].ToString();
                    TxtPackingForwardingAmt.Text = dtHeader.Rows[0]["PackingAmount"].ToString();
                    TxtTotTax.Text = dtHeader.Rows[0]["TaxTotal"].ToString();
                    TxtOtherCharge.Text = dtHeader.Rows[0]["OtherCharges"].ToString();
                    TxtFreight.Text = dtHeader.Rows[0]["Freight"].ToString();
                    TxtDiscountPer.Text = dtHeader.Rows[0]["DiscountPer"].ToString();
                    TxtDiscountAmt.Text = dtHeader.Rows[0]["DiscountAmount"].ToString();
                    TxtGrandTot.Text = dtHeader.Rows[0]["GrandTotal"].ToString();
                    TxtNetTot.Text = dtHeader.Rows[0]["NetTotal"].ToString();
                    if (dtHeader.Rows[0]["ChkRound"].ToString() == "1")
                    {
                        ChkRndAmt.Checked = true;
                    }
                    else
                    {
                        ChkRndAmt.Checked = false;
                    }
                    TxtRndAmt.Text = dtHeader.Rows[0]["RoundAmount"].ToString();
                    cmbtds.Text = dtHeader.Rows[0]["TDS"].ToString();
                    txtTdsTypeCode.Text = dtHeader.Rows[0]["TDSTypeCode"].ToString();
                    txtTdsTypeName.Text = dtHeader.Rows[0]["TDSTypeName"].ToString();
                    TxtTDSPer.Text = dtHeader.Rows[0]["TDSPer"].ToString();
                    TxtTDSAmt.Text = dtHeader.Rows[0]["TDSAmount"].ToString();
                    txtTdsValue.Text = dtHeader.Rows[0]["TDSValue"].ToString();
                    txtTdsAccCode.Text = dtHeader.Rows[0]["TdsAccCode"].ToString();
                    txtTdsAccName.Text = dtHeader.Rows[0]["TdsAccName"].ToString();
                    if (dtHeader.Rows[0]["ChkRoundTDS"].ToString() == "1")
                    {
                        ChkTDSRnd.Checked = true;
                    }
                    else
                    {
                        ChkTDSRnd.Checked = false;
                    }
                    if (dtHeader.Rows[0]["ChkTDSWithoutService"].ToString() == "1")
                    {
                        ChkTdsWithoutservice.Checked = true;
                    }
                    else
                    {
                        ChkTdsWithoutservice.Checked = false;
                    }
                    txtTds30kvalue.Text = dtHeader.Rows[0]["Below30000PerAnnum"].ToString();
                    txtTdsAdvance.Text = dtHeader.Rows[0]["TDSDeducted"].ToString();
                    txttransporter.Text = dtHeader.Rows[0]["TransPorter"].ToString();
                    txtMaterial.Text = dtHeader.Rows[0]["Material"].ToString();
                    txtOthers.Text = dtHeader.Rows[0]["Others"].ToString();
                    txtServiceTaxAmt.Text = dtHeader.Rows[0]["ServTax"].ToString();
                   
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

        private void FillGrid(string Load)
        {
            try
            {
                GrdSCashPayment.Rows.Clear();
                DataTable dt1 = new DataTable();
                if (Load == "ShowAll")
                {
                    dt1 = BL.SelectCashPayments(TxtVocherNo.Text, "FillGrid", MdlAuto.StrAccYear, "", "", "", "");
                }
                else
                {
                    dt1 = BL.SelectCashPayments(TxtVocherNo.Text, "FillGrid1", MdlAuto.StrAccYear, "", "", "", "");
                }
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        GrdSCashPayment.Rows.Add();
                        GrdSCashPayment.Rows[i].Cells[0].Value = dt1.Rows[i]["VoucherNo"].ToString();
                        GrdSCashPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt1.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCashPayment.Rows[i].Cells[2].Value = dt1.Rows[i]["PaidByCode"].ToString();
                        GrdSCashPayment.Rows[i].Cells[3].Value = dt1.Rows[i]["PaidByName"].ToString();
                        GrdSCashPayment.Rows[i].Cells[4].Value = dt1.Rows[i]["AccountCode"].ToString();
                        GrdSCashPayment.Rows[i].Cells[5].Value = dt1.Rows[i]["AccountName"].ToString();
                        GrdSCashPayment.Rows[i].Cells[6].Value = dt1.Rows[i]["TotalAmount"].ToString();
                        GrdSCashPayment.Rows[i].Cells[10].Value = dt1.Rows[i]["LocationCode"].ToString();
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashPayment.Rows[i].Cells[10].Value.ToString());
                        GrdSCashPayment.Rows[i].Cells[7].Value = LocationName;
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

        
        private void TxtSVocherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //    Callsearch("CashPayment");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                //    FrmV.ShowDialog(this);

                Callsearch("voucher");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void TxtSVocherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                //   SW.VisibleF1Hlp(TxtSVocherNo, LblHelp, 0);    
                if (TxtSVocherNo.Text == "Press F1 For Help")
                {
                    TxtSVocherNo.Text = "";
                    TxtSVocherNo.ForeColor = Color.Black;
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

        private void TxtSVocherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("voucher");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void TxtSVocherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("voucher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSVocherNo.Clear();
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

        private void TxtSVocherNo_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblHelp.Visible = false;
                if (TxtSVocherNo.Text.Length == 0)
                {
                    TxtSVocherNo.Text = "Press F1 For Help";
                    TxtSVocherNo.ForeColor = Color.LightGray;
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

        private void TxtSVocherNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSVocherNo.Text != "")
            //    {
            //        DataTable dt1 = new DataTable();
            //  dt1 = BL.SelectCashPayments(TxtSVocherNo.Text, "TextChanged", MdlAuto.StrAccYear, "", "", "", "");
            //        GrdSCashPayment.Rows.Clear();
            //        if (dt1.Rows.Count > 0)
            //        {
            //            for (int i = 0; i < dt1.Rows.Count; i++)
            //            {
            //                GrdSCashPayment.Rows.Add();
            //                GrdSCashPayment.Rows[i].Cells[0].Value = dt1.Rows[i]["VoucherNo"].ToString();
            //                GrdSCashPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt1.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                GrdSCashPayment.Rows[i].Cells[2].Value = dt1.Rows[i]["PaidByCode"].ToString();
            //                GrdSCashPayment.Rows[i].Cells[3].Value = dt1.Rows[i]["PaidByName"].ToString();
            //                GrdSCashPayment.Rows[i].Cells[4].Value = dt1.Rows[i]["AccountCode"].ToString();
            //                GrdSCashPayment.Rows[i].Cells[5].Value = dt1.Rows[i]["AccountName"].ToString();
            //                GrdSCashPayment.Rows[i].Cells[6].Value = dt1.Rows[i]["TotalAmount"].ToString();
            //                GrdSCashPayment.Rows[i].Cells[10].Value = dt1.Rows[i]["LocationCode"].ToString();
            //                string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashPayment.Rows[i].Cells[10].Value.ToString());
            //                GrdSCashPayment.Rows[i].Cells[7].Value = LocationName;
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

        private void GrdSCashReceipt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSCashPayment.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Cash Payment");
                        //FrmCashPayments_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP5.Enabled = true;
                        string Cash = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value);
                        TxtLocationCode.Text = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[10].Value);
                        TxtVocherNo.Text = Cash.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        txtCodeGen.Text = SW.SWGet_Name("Codegen", "Tbl_CashPaymentHt", "VoucherNo", Cash);

                        DisplayHeaderTable(Cash, "SelectHd");
                        DisplayDtTable(Cash, "SelectDt");
                        dtBillLoad = new DataTable();
                        dtBillLoad = BL.SelectCashPayments(Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "SelectDtBill", "", "", "", "", TxtLocationCode.Text);
                        DtDataBills = dtBillLoad;
                        DtCostCenter = new DataTable();
                        DtCostCenter = BL.SelectCashPayments(Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "SelectPaymentCost", MdlAuto.StrAccYear, "", "", "", TxtLocationCode.Text);
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "CASH PAYMENT");
                        if (DTValue.Rows.Count > 0)
                        {
                            ChkByTo = DTValue.Rows[0]["ByTo"].ToString();
                            ChkAccountCode = DTValue.Rows[0]["AccountCode"].ToString();
                            PNetTot = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PNetTot = 0;
                        }

                        //if (ChkWoBill.Checked == true)
                        //{

                        //}
                        //else
                        //{
                        //      DisplayDtBill(Cash, "SelectDtBill");
                        //}

                        TbCtrlCashReceipts.SelectedTab = Add;
                        TxtPaidByCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSCashPayment.CurrentCell.ColumnIndex == 9)
                    {
                        SW.SetFunctionalrights("Accounts", "Cash Payment");
                        //FrmCashPayments_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        //if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        //{
                        //    if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                        //    {
                        //        if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                        //        {
                        //            if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                        //            {
                        //                if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                        //                {
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                String LocationCode = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[10].Value);
                                                DeleteDtData = BL.SelectCashPayments(Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", LocationCode);
                                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSCashPayment.CurrentRow.Cells[0].Value), "CP", "Delete");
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
                                                FillGrid("");
                                            }
                                        //}
                                    //}
                                //}
                           // }
                       // }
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

        private void GrdSCashReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCashPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCashReceipt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCashPayment);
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
                if (TbCtrlCashReceipts.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        DTP5.Enabled = true;
                        SW.SWCntrlsClear(this);
                        GrdCashPayment.Rows.Clear();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        Digit();
                        TdsEnable();
                    }
                    //BtnSubmit.Text = "&Submit";
                }
                if (TbCtrlCashReceipts.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    GrdCashPayment.Rows.Clear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    Digit();
                    TdsEnable();
                    CodeGen();

                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }

                    txtLocCode.ForeColor = Color.Gray;
                    txtLocCode.Text = "Press F1 For Help";
                    this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                    this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);
                    TxtSVocherNo.ForeColor = Color.Gray;
                    TxtSVocherNo.Text = "Press F1 For Help";
                    this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                    this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);
                    txtsAccname.ForeColor = Color.Gray;
                    txtsAccname.Text = "Press F1 For Help";
                    this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
                    this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);

                    FillGrid("");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        TxtTotalCredit.Clear();
                        TxtAmountWords.Clear();
                        TxtTotalDebit.Clear();
                        GrdCashPayment.Rows.Clear();
                        SW.SetFunctionalrights("Accounts", "Cash Payment");
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                    }
                    if (StrAction == "Update")
                    {
                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnUpdatePayee.Visible = true;
                        }
                        else
                        {
                            BtnUpdatePayee.Visible = false;
                        }
                    }
                    else
                    {
                        BtnUpdatePayee.Visible = false;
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //                if (TxtSVocherNo.Text == "")
            //                {
            //                    dt = BL.SelectCashPayments("", "Type1", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "");
            //                    //StrSql = "Select Distinct A.VoucherNo,VoucherDate,PaidByCode,PaidByName,AccountCode,AccountName,TotalAmount From Tbl_CashPaymentHt A,Tbl_BankPaymentDt B Where A.VoucherNo=B.VoucherNo and VoucherDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)Order By VoucherDate Desc";
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    dt = BL.SelectCashPayments(TxtSVocherNo.Text, "Type2", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "");
            //                    //StrSql = "Select Distinct A.VocherNo,VocherDate,PaidByCode,PaidByName,AccountCode,AccountName,TotalAmount From Tbl_CashPaymentHt A,Tbl_BankPaymentDt B Where A.VoucherNo=B.VoucherNo and VoucherDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.VoucherNo='" + TxtSVocherNo.Text + "'Order By VoucherDate Desc";
            //                }                           
            //                //int row = 0;
            //                GrdSCashPayment.Rows.Clear();
            //                if (dt.Rows.Count>0)
            //                {
            //                    for(int i=0;i<dt.Rows.Count;i++)
            //                    {
            //                        GrdSCashPayment.Rows.Add();
            //                        GrdSCashPayment.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSCashPayment.Rows[i].Cells[2].Value = dt.Rows[i]["PaidByCode"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[3].Value = dt.Rows[i]["PaidByName"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[4].Value = dt.Rows[i]["AccountCode"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString();
            //                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashPayment.Rows[i].Cells[10].Value.ToString());
            //                        GrdSCashPayment.Rows[i].Cells[7].Value = LocationName;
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //                if (TxtSVocherNo.Text == "")
            //                {
            //                    dt = BL.SelectCashPayments("", "Type1", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "");
            //                    //StrSql = "Select Distinct A.VoucherNo,VoucherDate,PaidByCode,PaidByName,AccountCode,AccountName,TotalAmount From Tbl_CashPaymentHt A,Tbl_BankPaymentDt B Where A.VoucherNo=B.VoucherNo and VoucherDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)Order By VoucherDate Desc";
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    dt = BL.SelectCashPayments(TxtSVocherNo.Text, "Type2", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "");
            //                    //StrSql = "Select Distinct A.VocherNo,VocherDate,PaidByCode,PaidByName,AccountCode,AccountName,TotalAmount From Tbl_CashPaymentHt A,Tbl_BankPaymentDt B Where A.VoucherNo=B.VoucherNo and VoucherDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.VoucherNo='" + TxtSVocherNo.Text + "'Order By VoucherDate Desc";
            //                }
            //               // int row = 0;
            //                GrdSCashPayment.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdSCashPayment.Rows.Add();
            //                        GrdSCashPayment.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSCashPayment.Rows[i].Cells[2].Value = dt.Rows[i]["PaidByCode"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[3].Value = dt.Rows[i]["PaidByName"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[4].Value = dt.Rows[i]["AccountCode"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();
            //                        GrdSCashPayment.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString();
            //                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashPayment.Rows[i].Cells[10].Value.ToString());
            //                        GrdSCashPayment.Rows[i].Cells[7].Value = LocationName;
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

        private void TxtTotalAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtTotalAmount.Text, e);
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
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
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
                if (DTP3.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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
                if (DTP4.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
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

        private void TxtTotalAmount_Leave(object sender, EventArgs e)
        {
            try
            {
                TxtAmountWords.Text = SW.SWAmtToWord(TxtTotalAmount.Text);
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
                TxtBillDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtVocherDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Voucher Date") == false)
                    {
                        TxtBillDate.Text = "";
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

        }



        private void TxtPaidByCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Paidacc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void TxtPaidByCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Paidacc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void TxtPaidByCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Paidacc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "CP";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVocherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashPayment_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCashPayment, 0, 13);
                }

                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCashPayment.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }


                # region Old Code
                if (GrdCashPayment.Rows[0].Cells[0].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdCashPayment.Rows[0].Cells[0].Value)))
                    {

                if (((Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY" && GrdCashPayment.CurrentCell.ColumnIndex == 4 && Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[3].Value) > 0)
                   || (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "TO" && GrdCashPayment.CurrentCell.ColumnIndex == 4 &&
                   Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[4].Value) > 0))
                   && Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "" && e.KeyCode == Keys.Enter)
                {
                       if (string.IsNullOrEmpty(Convert.ToString(GrdCashPayment.CurrentRow.Cells[3].Value)))
                        {
                            GrdCashPayment.CurrentRow.Cells[3].Value = "0.0";
                        }

                        if (Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[3].Value) > 0)
                        {
                            string strBillReference = SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "AccYear", MdlAuto.StrAccYear);
                            if (strBillReference == "YES")
                            {
                                GrpWoBills.Visible = false;
                                GrpBills.Visible = true;
                                grpCostCentre.Visible = false;
                                GrpBills.BringToFront();
                                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    txtAmount.Text = GrdCashPayment.CurrentRow.Cells[3].Value.ToString();
                                }
                                else
                                {
                                    txtAmount.Text = GrdCashPayment.CurrentRow.Cells[4].Value.ToString();
                                }
                                SohwLedgerValue(GrdCashPayment.CurrentRow.Cells[1].Value.ToString());
                                GrdSupplierPayment.Focus();

                                int intbillcount = 0;
                                if (DtDataBills.Rows.Count > 0)
                                {
                                    GrdSupplierPayment.Rows.Clear();

                                    if (DtDataBills.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                        {
                                            if (DtDataBills.Rows[i][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                                            {
                                                GrdSupplierPayment.Rows.Add();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["BillNo"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["BillAmount"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                                GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountPaid"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                                intbillcount = intbillcount + 1;
                                            }
                                        }


                                        CallSubTotal();

                                        if (GrdSupplierPayment.Rows.Count <= 1)
                                        {
                                            GrdSupplierPayment.Rows.Clear();
                                            dt = BL.SelectCashPayments("", "Bills", "", "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "");
                                            if (dt.Rows.Count > 0)
                                            {
                                                for (int i = 0; i < dt.Rows.Count; i++)
                                                {
                                                    GrdSupplierPayment.Rows.Add();
                                                    GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                                    GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                                    GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                    GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                                    GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                                    GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                                    GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                                }



                                                //SubTotalBillWise();
                                            }
                                            else
                                            {
                                                GrdSupplierPayment.Rows.Clear();
                                                GrdSupplierPayment.Rows.Add();
                                                GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
                                                GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
                                                GrdSupplierPayment.Rows[0].Cells[2].Value = "";
                                                GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                                                GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
                                                GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
                                                GrdSupplierPayment.Rows[0].Cells[10].Value = "";
                                            }

                                        }
                                    }
                                }
                                else
                                {
                                    GrdSupplierPayment.Rows.Clear();
                                    dt = BL.SelectCashPayments("", "Bills", "", "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "");
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdSupplierPayment.Rows.Add();
                                            GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                            GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                        }


                                        //SubTotalBillWise();
                                    }
                                    else
                                    {
                                        GrdSupplierPayment.Rows.Clear();
                                        GrdSupplierPayment.Rows.Add();
                                        GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
                                        GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
                                        GrdSupplierPayment.Rows[0].Cells[2].Value = "";
                                        GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                                        GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
                                        GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
                                        GrdSupplierPayment.Rows[0].Cells[10].Value = "";
                                    }
                                }
                            }
                        }
                    

                }
            }
        }
#endregion


                




                if (e.KeyCode == Keys.F2)
                {

                    int intCount = DtDataBills.Rows.Count;
                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    
                    SW.STRowDelete(GrdCashPayment);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCashPayment.Rows.Insert(GrdCashPayment.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCashPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashPayment_CellEnter(object sender, DataGridViewCellEventArgs e)
        
        {
            try
            {
                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "TO")
                {
                    if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "")
                    {
                        GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                        GrdCashPayment.CurrentRow.Cells[4].ReadOnly = false;
                    }
                    else
                    {
                        GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                        GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                else if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
                {
                    if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "")
                    {
                        GrdCashPayment.CurrentRow.Cells[3].ReadOnly = false;
                        GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                        GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                        GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }

                if (GrdCashPayment.CurrentCell.ColumnIndex == 1)
                {
                    LblGrdF1.Visible = true;
                }
                else
                {
                    LblGrdF1.Visible = false;
                }
                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) == "" || Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) == null)
                {
                    GrdCashPayment.CurrentRow.Cells[1].ReadOnly = true;
                    GrdCashPayment.CurrentRow.Cells[2].ReadOnly = true;
                    // GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdCashPayment.CurrentRow.Cells[1].ReadOnly = false;
                    GrdCashPayment.CurrentRow.Cells[2].ReadOnly = false;
                    //GrdCashPayment.CurrentRow.Cells[3].ReadOnly = false;
                }
                LblRowInsert.Visible = true;
                if (GrdCashPayment.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }
                SubTotal();
                AccountTotalCal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashPayment_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;

                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "TO")
                {
                    GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdCashPayment.CurrentRow.Cells[4].ReadOnly = false;
                }
                else if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
                {
                    GrdCashPayment.CurrentRow.Cells[3].ReadOnly = false;
                    GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                }

                SubTotal();
                AccountTotalCal();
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
            try
            {
                Double _Amount, _GridAmount, _TotalAmt;
                _Amount = 0; _TotalAmt = 0;
                for (int i = 0; i < GrdCashPayment.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdCashPayment.Rows[i].Cells[3].Value);
                    GrdCashPayment.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdCashPayment.Rows[i].Cells[3].Value);
                    GrdCashPayment.Rows[i].Cells[3].Value = _GridAmount;
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                TxtTotalAmount.Text = (_TotalAmt.ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashPayment_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCashPayment.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void TxtPaidByCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtLocationName, LblReceivedHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPaidByCode_Leave(object sender, EventArgs e)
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {


                TxtVocherDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");

                if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_CashPaymentHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate.ToString() != "")
                        TxtVocherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                }


                txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                if (Convert.ToDateTime(TxtVocherDate.Text) > DateTime.Now)
                {
                    TxtVocherDate.Text = "";
                    MessageBox.Show("Voucher Date Should not be greater than Current Date");
                }
                else
                {
                    return;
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

        private void TxtTotalAmount_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String Amtwords;
                Amtwords = SW.SWAmtToWord(Convert.ToString(TxtTotalAmount.Text));
                TxtAmountWords.Text = Amtwords.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDate);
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

        private void TxtBillDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtBillDate);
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

        private void TxtVocherDate_Validated(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                codegenew();
            }
            GrdCashPayment.Focus();

        }

        private void DTP5_Validated(object sender, EventArgs e)
        {

        }

        private void DTP5_Leave(object sender, EventArgs e)
        {

            try
            {

                if (TxtLocationCode.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == true)
                    {

                    }
                    else
                    {
                        TxtVocherDate.Text = "";
                        MessageBox.Show("Voucher Date Should be Within the Accounting Year");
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

        private void TxtVocherDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmCashPayments_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cash Payments", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cash Payments", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void BtnUpdatePayee_Click(object sender, EventArgs e)
        {
            try
            {
                string com = txtCodeGen.Text + TxtVocherNo.Text;
                dt = BL.UpdatePayee(com.ToString(), txtPayeeName.Text, "BankPayment");

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void TxtPaidByCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    String LocationCode = TxtLocationCode.Text;
                    CheckNo = "0";
                    dt = BL.SelectCashPayments(TxtPaidByCode.Text, "paidbycode", "", "", "", "", LocationCode);
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0][0].ToString() == "")
                        {
                            CheckNo = "0";
                        }
                        else
                        {
                            CheckNo = dt.Rows[0][0].ToString();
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

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCancel.Checked == true)
                {
                    TxtCancelReason.Enabled = true;
                    TxtCancelReason.Tag = "S Cancel Reaason";
                }
                else
                {
                    TxtCancelReason.Clear();
                    TxtCancelReason.Enabled = false;
                    TxtCancelReason.Tag = "";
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

        private void GrdCashPayment_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdCashPayment.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);
                }
            }

        }

        private void ChkWoBill_CheckedChanged(object sender, EventArgs e)
        {


        }

        private void ChkWoBill_Click(object sender, EventArgs e)
        {



        }

        private void CmbPaymentType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbPaymentType.Text == "Cash" || CmbPaymentType.Text == "Advance(Cash)")
                {
                    //GrpAcc.Visible = true;
                    GrpCheque.Visible = false;
                    //TxtAccountCode.Tag = "S Account Code";

                }
                else if (CmbPaymentType.Text == "Cheque" || CmbPaymentType.Text == "Advance(Cheque)")
                {
                    LblDDChequeNo.Visible = true;
                    TxtDDChequeNo.Visible = true;

                    //  TxtDDChequeNo.Tag = "S DD Cheque No";
                    //TxtAccountCode.Tag = "";
                    LblNEFT.Visible = false;
                    TxtNEFTNo.Visible = false;
                    GrpCheque.Visible = true;
                    // GrpAcc.Visible = false;
                }
                else if (CmbPaymentType.Text == "NEFT")
                {
                    LblDDChequeNo.Visible = false;
                    TxtDDChequeNo.Visible = false;
                    TxtDDChequeNo.Tag = "";
                    //  TxtAccountCode.Tag = "";

                    LblNEFT.Visible = true;
                    TxtNEFTNo.Visible = true;
                    GrpCheque.Visible = true;
                    // GrpAcc.Visible = false;
                }
                else
                {
                    //GrpAcc.Visible = false;
                    GrpCheque.Visible = false;

                    // TxtAccountCode.Tag = "";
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

        public void DisplayDtBill(String Voucherno, String Type)
        {
            try
            {
               // String LocationCode = Convert.ToString(GrdSCashPayment.CurrentRow.Cells[9].Value);
                dt = BL.SelectCashPayments(Voucherno, "SelectDtBill", "", "", "", "", TxtLocationCode.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdSupplierPayment.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSupplierPayment.Rows.Add();
                        GrdSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                        if (dt.Rows[i]["BillDate"].ToString() != "" && dt.Rows[i]["BillDate"].ToString() != null)
                        {
                            GrdSupplierPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdSupplierPayment.Rows[i].Cells[1].Value = "";
                        }
                        GrdSupplierPayment.Rows[i].Cells[2].Value = dt.Rows[i]["BillAmount"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BalanceAmount"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["AmountPaid"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[5].Value = dt.Rows[i]["TDS"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[6].Value = dt.Rows[i]["Balance"].ToString();
                        if (dt.Rows[i]["CheckSelect"].ToString() == "1")
                        {
                            GrdSupplierPayment.Rows[i].Cells[7].Value = true;
                        }
                        else
                        {
                            GrdSupplierPayment.Rows[i].Cells[7].Value = false;
                        }
                        if (dt.Rows[i]["CheckDbFlag"].ToString() == "1")
                        {
                            GrdSupplierPayment.Rows[i].Cells[9].Value = true;
                        }
                        else
                        {
                            GrdSupplierPayment.Rows[i].Cells[9].Value = false;
                        }
                        GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["DbAmount"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["Reason"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[12].Value = dt.Rows[i]["Division"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[13].Value = dt.Rows[i]["VoucherNo2"].ToString();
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



        private void GrdSupplierPayment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSupplierPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSupplierPayment_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

            try
            {
                SW.SWRowHeaderNo(GrdSupplierPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPayment_CellEnter(object sender, DataGridViewCellEventArgs e)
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

        private void GrdSupplierPayment_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
             

                if (e.ColumnIndex == 5)
                {
                    //int SelectVal = 0;
                    //SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                    //if (SelectVal == 1 &&  GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value=="")
                    //{
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                    //}

                    //if (TxtTotalAmount.Text == "") TxtTotalAmount.Text = "0.00";
                    //if (txtAmount.Text == "") txtAmount.Text = "0.00";

                    //if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value)))
                    //{
                    //    if ((Convert.ToDouble(TxtTotalAmount.Text) > Convert.ToDouble(txtAmount.Text)))
                    //    {
                    //        MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                            
                    //    }
                    //}
        
                }


                //LblRowInsert.Visible = false;
            
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPayment_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupplierPayment, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (Convert.ToString(GrdSupplierPayment.CurrentRow.Cells[0].Value) == "New Ref.")
                    {
                        SW.STRowDelete(GrdSupplierPayment);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSupplierPayment.Rows.Insert(GrdSupplierPayment.CurrentRow.Index, DataGrid);
                }


                if (GrdSupplierPayment.CurrentCell.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value));

                        if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                        {
                            //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text));
                        }
                    }


                    if (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) > 0)
                    {
                        if (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) > Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value))
                        {
                            MessageBox.Show("Paid Amount Should Not Be Greater Than Balance Amount", SW.strCompanyName);
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = "0.0";
                        }
                    }



                    CallSubTotal();
                    CalculateDifference();
                }
                if (GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value != null)
                {
                    CallSubTotal();
                    CalculateDifference();
                }
                

                string RefType = Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value);
                if (RefType == "New Ref.")
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Debit";
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                }
                else if (RefType == "Against Ref.")
                {
                     GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                }

                SW.SWRowHeaderNo(GrdSupplierPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("CostCentre");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void txtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("CostCentre");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (BtnSubmit.Text == "&Submit")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                        Callsearch("CostCentre");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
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

        private void txtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(TxtLocationName, LblReceivedHelp, 0);
            }
        }

        private void txtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblReceivedHelp.Visible = false;
                CodeGen();
            }
        }

        private void txtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }
        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GrdCashPayment.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdCashPayment.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdCashPayment.Rows[i].Cells[4].Value);
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();
        }
        private void GrdCashPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
            
        {
           
                #region Old Code
//             try
  //          {


                //    if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "" && GrdCashPayment.CurrentCell.ColumnIndex == 3)
                //    {
                    
                //        string strBillReference = SW.SWGet_Name("billreference", "Tbl_Account", "AccCode", GrdCashPayment.CurrentRow.Cells[1].Value.ToString());
                //        if (strBillReference == "YES")
                //        {
                //            GrpWoBills.Visible = false;
                //            GrpBills.Visible = true;
                //            grpCostCentre.Visible = false;
                //            GrpBills.BringToFront();
                //            //txtAmount.Text = GrdCashPayment.CurrentRow.Cells[2].Value.ToString();
                //            int intbillcount = 0;
                //            if (DtDataBills.Rows.Count > 0)
                //            {
                //                GrdSupplierPayment.Rows.Clear();

                //                if (DtDataBills.Rows.Count > 0)
                //                {
                //                    for (int i = 0; i < DtDataBills.Rows.Count; i++)
                //                    {
                //                        if (DtDataBills.Rows[i][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                //                        {
                //                            GrdSupplierPayment.Rows.Add();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["BillNo"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["BillAmount"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountPaid"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                //                            GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                //                            intbillcount = intbillcount + 1;
                //                        }
                //                    }
                //                    if (GrdSupplierPayment.Rows.Count <= 1)
                //                    {
                //                        GrdSupplierPayment.Rows.Clear();
                //                        dt = BL.SelectCashPayments("", "Bills", "", "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "");
                //                        if (dt.Rows.Count > 0)
                //                        {
                //                            for (int i = 0; i < dt.Rows.Count; i++)
                //                            {
                //                                GrdSupplierPayment.Rows.Add();
                //                                GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                //                                GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                //                                GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                //                                GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                //                                GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                //                                GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                //                                GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                //                            }

                //                            //SubTotalBillWise();
                //                        }
                //                        else
                //                        {
                //                            GrdSupplierPayment.Rows.Clear();
                //                            GrdSupplierPayment.Rows.Add();
                //                            GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
                //                            GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
                //                            GrdSupplierPayment.Rows[0].Cells[2].Value = "";
                //                            GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                //                            GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
                //                            GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
                //                            GrdSupplierPayment.Rows[0].Cells[10].Value = "";
                //                        }

                //                    }
                //                }
                //            }
                //            else
                //            {
                //                GrdSupplierPayment.Rows.Clear();
                //                dt = BL.SelectCashPayments("", "Bills", "", "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "");
                //                if (dt.Rows.Count > 0)
                //                {
                //                    for (int i = 0; i < dt.Rows.Count; i++)
                //                    {
                //                        GrdSupplierPayment.Rows.Add();
                //                        GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                //                        GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                //                        GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                //                        GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                //                        GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                //                        GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                //                        GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();

                //                        //if (GrdSupplierPayment.Rows[i].Cells[0].Value == "Against Ref.")
                //                        //{
                //                        //   ChkSelect.ReadOnly=true;
                //                        //}

                //                    }

                //                    //SubTotalBillWise();
                //                }
                //                else
                //                {
                //                    GrdSupplierPayment.Rows.Clear();
                //                    GrdSupplierPayment.Rows.Add();
                //                    GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
                //                    GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
                //                    GrdSupplierPayment.Rows[0].Cells[2].Value = "";
                //                    GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                //                    GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
                //                    GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
                //                    GrdSupplierPayment.Rows[0].Cells[10].Value = "";
                //                }
                //            }
                //        }
                //    }
                //    else 
                    
                //        if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[3].Value) > 0 && GrdCashPayment.CurrentCell.ColumnIndex == 6)
                //    {
                //        DataTable dts = new DataTable();
                //        dts = BL.SelectExpenseJournal(GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "");
                //        if (dts.Rows.Count > 0)
                //        {

                //            GrpWoBills.Visible = false;
                //            GrpBills.Visible = false;
                //            grpCostCentre.Visible = true;
                //            grpCostCentre.BringToFront();
                //            int intRow = 0;
                //            txtCostCenterAmount.Text = GrdCashPayment.CurrentRow.Cells[3].Value.ToString();
                //            if (DtCostCenter.Rows.Count > 0)
                //            {
                //                GrdCostCenter.Rows.Clear();
                //                for (int i = 0; i < DtCostCenter.Rows.Count; i++)
                //                {
                //                    if (DtCostCenter.Rows[i][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                //                    {
                //                        GrdCostCenter.Rows.Add();
                //                        GrdCostCenter.Rows[intRow].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                //                        GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                //                        GrdCostCenter.Rows[intRow].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                //                        GrdCostCenter.Rows[intRow].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                //                        GrdCostCenter.Rows[intRow].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                //                        intRow = intRow + 1;
                //                    }
                //                }
                //                if (GrdCostCenter.Rows.Count <= 1)
                //                {
                //                    dt = BL.SelectCashPayments(TxtVocherNo.Text, "SelectCostCenter", "", "", "", "", TxtLocationCode.Text);
                //                    GrdCostCenter.Rows.Clear();
                //                    if (dt.Rows.Count > 0)
                //                    {
                //                        for (int i = 0; i < dt.Rows.Count; i++)
                //                        {
                //                            GrdCostCenter.Rows.Add();
                //                            GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                //                            GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                //                            GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                //                            GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                //                            GrdCostCenter.Rows[i].Cells[4].Value = "0.00";

                //                        }
                //                    }
                //                }
                //            }
                //            else
                //            {
                //                dt = BL.SelectCashPayments(TxtVocherNo.Text, "SelectCostCenter", "", "", "", "", TxtLocationCode.Text);
                //                GrdCostCenter.Rows.Clear();
                //                if (dt.Rows.Count > 0)
                //                {
                //                    for (int i = 0; i < dt.Rows.Count; i++)
                //                    {
                //                        GrdCostCenter.Rows.Add();
                //                        GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                //                        GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                //                        GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                //                        GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                //                        GrdCostCenter.Rows[i].Cells[4].Value = "0.00";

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
#endregion
        }

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            GrpWoBills.Visible = true;
            GrpBills.Visible = false;
            GrpWoBills.BringToFront();
            GrdCashPayment.Focus();
        }

        private void TxtSupplierCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdSupplierPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text));
                if (SelectVal == 1)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                }

                //GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                CallSubTotal();
                CalculateDifference();
            }
        }

        private void GrdSupplierPayment_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSupplierPayment_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 0)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = "0.00";
                }
                else
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)==0 )
                    {
                        //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount.Text));
                    }
                }             

                if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value)))
                {
                    if (GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value != null)
                    {
                        CallSubTotal();
                        CalculateDifference();
                    }

                }

        }
      
        private void CallSubTotal()
        {

            try
            {

                double dblTotal = 0;
                double CrTotal = 0;
                double NewReffTotal = 0;

                for (int i = 0; i < GrdSupplierPayment.Rows.Count - 1; i++)
                {
                    if (GrdSupplierPayment.Rows[i].Cells[6].Value != null)
                    {
                        if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) != 0)
                        {

                            if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value) > 0)
                            {
                                if ((Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) > Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value)))
                                {
                                    GrdSupplierPayment.Rows[i].Cells[6].Value = GrdSupplierPayment.Rows[i].Cells[4].Value;
                                    MessageBox.Show("Received Amount  should equal to Bill Amount", SW.strCompanyName);
                                }
                            }
                            #region Old Code

                            //if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit")
                            //{
                            //    dblTotal = dblTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            //}

                            //else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                            //{
                            //    dblTotal = dblTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            //}

                            //else
                            //{
                            //    CrTotal = CrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            //}


                            #endregion

                            if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Credit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "Against Ref.")
                            {
                                CrTotal = CrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            }

                            else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "Against Ref.")
                            {
                                dblTotal = dblTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            }
                            else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                            {
                                NewReffTotal = NewReffTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            }

                        }
                    }
                }
                TxtTotCredit.Text = Math.Round(CrTotal,2).ToString();
                TxtTotalDebit.Text = Math.Round((dblTotal + NewReffTotal),2).ToString();
                #region Old Code
                //if (dblTotal >= CrTotal)
                //{
                //    TxtTotalAmount1.Text = (dblTotal - CrTotal).ToString();
                //}
                //else
                //{
                //    TxtTotalAmount1.Text = (CrTotal - dblTotal).ToString();
                //}

                #endregion

                TxtTotalAmount1.Text = Math.Round(((CrTotal - dblTotal) + NewReffTotal),2).ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void btnOk_Click_1(object sender, EventArgs e)
        {

            if (string.IsNullOrEmpty(Convert.ToString(GrdCashPayment.Rows[CurrentRow].Cells[1].Value)))
            {
                MessageBox.Show("Check Main Grid Account Code", SW.strCompanyName);
                return;
            }

            if (Convert.ToDouble(txtAmount.Text) == Convert.ToDouble(TxtTotalAmount1.Text))
            {

          
            int intCount = DtDataBills.Rows.Count;
            intCount = GrdSupplierPayment.Rows.Count;

            intCount = DtDataBills.Rows.Count;
            if (intCount > 0)
            {
                while (intCount > 0)
                {
                    if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdCashPayment.Rows[CurrentRow].Cells[1].Value.ToString())
                    {
                        DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                    }

                    intCount -= 1;
                }
            }
            DataRow DRowBilll = null;
            string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text; //+ "/" + TxtAccountYear.Text;
            for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
            {
                if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) > 0)
                {
                    DRowBilll = DtDataBills.NewRow();
                    DRowBilll["VoucherNo"] = Convert.ToString(com);
                    DRowBilll["AccCode"] = GrdCashPayment.Rows[CurrentRow].Cells[1].Value;
                    DRowBilll["AgainstRef"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value);
                    DRowBilll["BillNo"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value);
                    DRowBilll["BillDate"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[2].Value);
                    DRowBilll["BillAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[3].Value);
                    DRowBilll["BalanceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[4].Value);
                    DRowBilll["CheckSelect"] = Convert.ToInt16(GrdSupplierPayment.Rows[i].Cells[5].Value);
                    DRowBilll["AmountPaid"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[6].Value);
                    DRowBilll["Balance"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[8].Value);
                    DRowBilll["CrDr"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value);
                    DRowBilll["VoucherNo2"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[10].Value);
                    DRowBilll["DueDays"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[11].Value);
                    DRowBilll["LocationCode"] = TxtLocationCode.Text;
                    DRowBilll["RowNo"] = GrdCashPayment.Rows[CurrentRow].Index.ToString();
                    DRowBilll["SlNo"] = Convert.ToInt32(i + 1);
                    DtDataBills.Rows.Add(DRowBilll);
                    DtAllocateBills = DtDataBills;

                }
            }
            if (Convert.ToString(GrdCashPayment.Rows[CurrentRow].Cells[0].Value) == "BY")
            {
                GrdCashPayment.Rows[CurrentRow].Cells[3].Value = TxtTotalAmount1.Text;
            }
            else
            {
                GrdCashPayment.Rows[CurrentRow].Cells[4].Value = TxtTotalAmount1.Text;
            }
            GrdCashPayment.Rows[CurrentRow].Cells[4].Selected = true;
            GrdCashPayment.CurrentCell = GrdCashPayment.Rows[CurrentRow].Cells[4];
            GrpWoBills.Visible = true;
            GrpBills.Visible = false;
            grpCostCentre.Visible = false;
            GrpWoBills.BringToFront();
            GrdCashPayment.Focus();
            CurrentRow=GrdCashPayment.CurrentRow.Index;
            }
            else
            {
                MessageBox.Show("Bill Amount is MisMatch", SW.strCompanyName);
            }
        }

        private void GrdSupplierPayment_Validated(object sender, EventArgs e)
        {
            CallSubTotal();
            CalculateDifference();
        }

        private void btnCostCancel_Click(object sender, EventArgs e)
        {

            GrpWoBills.Visible = true;
            GrpBills.Visible = false;
            grpCostCentre.Visible = false;
            GrpWoBills.BringToFront();

        }

        private void btnCostOk_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(txtCostCenterAmount.Text) == Convert.ToDouble(txtCostTotal.Text))
            {
                int intCount = DtCostCenter.Rows.Count;
                intCount = GrdCostCenter.Rows.Count;





                intCount = DtCostCenter.Rows.Count;
                if (intCount > 0)
                {
                    while (intCount > 0)
                    {
                        ////old code
                        ///if (DtCostCenter.Rows[intCount - 1][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                        if (DtCostCenter.Rows[intCount - 1][1].ToString() == GrdCashPayment.Rows[CurrentRow].Cells[1].Value.ToString())
                        {
                            DtCostCenter.Rows.Remove(DtCostCenter.Rows[intCount - 1]);
                        }

                        intCount -= 1;
                    }
                }
                intCount = GrdCostCenter.Rows.Count;
                DataRow drRow;
                for (int i = 0; i < intCount - 1; i++)
                {
                    if (Convert.ToString(GrdCostCenter.Rows[i].Cells[0].Value) != "")
                    {
                        drRow = DtCostCenter.NewRow();
                        drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text;
                        drRow["AccCode"] = GrdCashPayment.Rows[CurrentRow].Cells[1].Value.ToString();
                        drRow["LocationCode"] = GrdCostCenter.Rows[i].Cells[0].Value.ToString();
                        drRow["CostCenterCode"] = GrdCostCenter.Rows[i].Cells[2].Value.ToString();
                        drRow["CostCenterName"] = GrdCostCenter.Rows[i].Cells[3].Value.ToString();
                        drRow["Amount"] = GrdCostCenter.Rows[i].Cells[4].Value.ToString();
                        drRow["RowNo"] = GrdCashPayment.Rows[CurrentRow].Index.ToString();
                        drRow["SlNo"] = i + 1;

                        DtCostCenter.Rows.Add(drRow);

                    }
                }
                GrpWoBills.Visible = true;
                GrpBills.Visible = false;
                grpCostCentre.Visible = false;
                GrpWoBills.BringToFront();
                CurrentRow = GrdCashPayment.CurrentRow.Index;
            }
            else
            {
                MessageBox.Show("Cost Center Amount Mismatch");
                return;
            }




        }

        private void GrdCostCentre_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0;

            for (int i = 0; i < GrdCostCenter.Rows.Count; i++)
            {
                if (GrdCostCenter.Rows[i].Cells[4].Value != null)
                {
                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value));
                }
            }
            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void GrdCostCentre_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0;

            for (int i = 0; i < GrdCostCenter.Rows.Count; i++)
            {
                if (GrdCostCenter.Rows[i].Cells[4].Value != null)
                {
                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value));
                }
            }
            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void GrdCostCentre_Validated(object sender, EventArgs e)
        {
            double dblTotal = 0;


            for (int i = 0; i < GrdCostCenter.Rows.Count; i++)
            {
                if (GrdCostCenter.Rows[i].Cells[2].Value != null)
                {
                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCenter.Rows[i].Cells[2].Value));
                }
            }
            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void TxtVocherDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               // e.Handled = true;
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtVocherDate);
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

        private void GrdCostCenter_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            // Call home to base

            //base.OnCellFormatting(args);



            // First row always displays

            if (e.RowIndex == 0)

                return;
            if (e.ColumnIndex == 0 || e.ColumnIndex == 2 || e.ColumnIndex == 3 || e.ColumnIndex == 4)
            {
                return;
            }

            DataGridViewCell currCell = GrdCostCenter.Rows[e.RowIndex].Cells[1];

            DataGridViewCell prevCell = GrdCostCenter.Rows[e.RowIndex - 1].Cells[1];


            if ((currCell.Value == prevCell.Value) || (currCell.Value != null && prevCell.Value != null && currCell.Value.ToString() == prevCell.Value.ToString()))
            {

                e.Value = string.Empty;

                e.FormattingApplied = true;

            }
        }

        private void GrdCostCenter_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            //e.AdvancedBorderStyle.Bottom = DataGridViewAdvancedCellBorderStyle.None;



            // Ignore column and row headers and first row

            if (e.RowIndex < 1 || e.ColumnIndex < 0)

                return;
            if (e.ColumnIndex == 0 || e.ColumnIndex == 2 || e.ColumnIndex == 3 || e.ColumnIndex == 4)
            {
                return;
            }

            DataGridViewCell currCell = GrdCostCenter.Rows[e.RowIndex].Cells[1];

            DataGridViewCell prevCell = GrdCostCenter.Rows[e.RowIndex - 1].Cells[1];

            if ((currCell.Value == prevCell.Value) || (currCell.Value != null && prevCell.Value != null && currCell.Value.ToString() == prevCell.Value.ToString()))
            {
                e.AdvancedBorderStyle.Top = DataGridViewAdvancedCellBorderStyle.None;
            }

            else
            {
                e.AdvancedBorderStyle.Top = e.AdvancedBorderStyle.Top;
            }
        }

        private void cmbSeriveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            dt = BL.SelectExpenseJournal(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
            if (cmbSeriveType.Text=="")
            {
                txtTaxableValuePer.Text = "0.00";
                txtProviderPer.Text = "0.00";
                txtRecipientPer.Text = "0.00";
            }
            if (txtServiceValue.Text != "")
            {
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                    {
                        txtTaxableValuePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtTaxableValuePer.Text = "0.00";
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text)).ToString();
                    }
                    if (dt.Rows[0]["Provider"].ToString() != "")
                    {
                        txtProviderPer.Text = Convert.ToDouble(dt.Rows[0]["Provider"].ToString()).ToString();
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Provider"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtProviderPer.Text = "0.00";
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }
                    if (dt.Rows[0]["Receipent"].ToString() != "")
                    {
                        txtRecipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtRecipientPer.Text = "0.00";
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }

                }
            }
        }

        private void txtServicetaxDescription_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ServiceTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtServicetaxDescription_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);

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

        private void txtServicetaxDescription_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtSerTaxPer.Clear();
                    txtSerCessPer.Clear();
                    txtSerShCessPer.Clear();
                    txtServicetaxCode.Clear();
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

        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ExciseTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtExciseTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);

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

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtEdPer.Clear();
                    TxtCessPer.Clear();
                    TxtShCessPer.Clear();
                    txtExcisetaxCode.Clear();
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

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {

            try
            {

                Callsearch("SalesTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);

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

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSTPer.Clear();
                    txtSaleTaxCode.Clear();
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

        private void txtTdsTypeCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {

                Callsearch("TDSType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTdsTypeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);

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

        private void txtTdsTypeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);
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

        private void TxtTDSPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTDSPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtTDSPer.Text)))
                    {
                        TxtTDSPer.Text = "";
                        TxtTDSPer.Focus();
                    }
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectExpenseJournal(TxtTDSPer.Text, "DiffrentPercentage", MdlAuto.StrAccYear, "", "", txtTdsTypeCode.Text);
                    if (dt1.Rows.Count > 0)
                    {
                        //TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                        txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                        txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);

                    }
                    else
                    {
                        txtTdsAccCode.Text = "";
                        txtTdsAccName.Text = "";
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTds30kvalue_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void txtTdsAdvance_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void txttransporter_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void txtMaterial_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void txtServiceTaxAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void txtOthers_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtSubTotal_Validated(object sender, EventArgs e)
        {
            Digit();
            if (TxtSubTotal.Text != "")
            {

                txtExcisetaxCode.Text = "P00011";
                txtExciseTaxName.Text = "NO EXCISE DUTY";
                txtSaleTaxCode.Text = "P00013";
                txtSaleTaxName.Text = "NO SALES TAX";
                


                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text)).ToString();
            }

            CalculateNetTotal();
        }

        private void txtServiceValue_Validated(object sender, EventArgs e)
        {
            Digit();
            if (txtServiceValue.Text != "")
            {
                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtAdvance.Text)).ToString();
            }
            CalculateNetTotal();
        }

        private void GrdCashPayment_CellEndEdit(object sender, DataGridViewCellEventArgs e)
            {
            string val;
            try
            {
                if (e.RowIndex != -1)
                {
                   val=GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].FormattedValue as string;
     
                        if (e.ColumnIndex == 0 && string.IsNullOrEmpty(val) == false)
                        {
                            if (GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                            {
                                string a = "acdefghijklmnopqrsuvwxyz";
                                string b = a.ToUpper();
                                Regex objAlphaPattern = new Regex(a);
                                Regex objAlphaPattern1 = new Regex(b);

                                if (objAlphaPattern.IsMatch(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                                {
                                    GrdCashPayment.Columns[e.ColumnIndex].Selected = false;
                                    GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                                }
                                else
                                {
                                    string asad = Convert.ToString(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                                    string coval = Convert.ToString(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                                    if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                                    {

                                        Double TotalDebit = 0.00, TotalCredit = 0.00;
                                        for (int i = 1; i < GrdCashPayment.RowCount - 1; i++)
                                        {
                                            TotalDebit = TotalDebit + Convert.ToDouble(GrdCashPayment.Rows[i].Cells[3].Value);
                                            TotalCredit = TotalCredit + Convert.ToDouble(GrdCashPayment.Rows[i].Cells[4].Value);
                                        }
                                        if (Convert.ToDouble(GrdCashPayment.Rows[0].Cells[3].Value.ToString()) == 0)
                                        {
                                            GrdCashPayment.Rows[0].Cells[3].Value = ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtAdvance.Text)) - TotalDebit).ToString();
                                        }
                                        GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                        if (e.RowIndex == 1)
                                        {
                                            if (ChkEdEligible.Checked == true)
                                            {
                                                if (Convert.ToDouble(txtEdPer.Text) > 0 && Convert.ToDouble(txtEdAmount.Text) > 0)
                                                {
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[1].Value = txtLedgeCodeExcise.Text;
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[2].Value = txtLedgeNameExcise.Text;
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[3].Value = txtEdAmount.Text;
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                                    GrdCashPayment.Rows.Add();
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[1].Value = txtLedgeCodeCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[2].Value = txtLedgeNameCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[3].Value = TxtCessAmt.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                                    GrdCashPayment.Rows.Add();
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[1].Value = txtLedgeCodeShCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[2].Value = txtLedgeNameShCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[3].Value = TxtShCessAmt.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                                }
                                            }
                                            if (ChkServiceEligible.Checked == true)
                                            {
                                                if (Convert.ToDouble(txtSerTaxPer.Text) > 0 && Convert.ToDouble(txtSerTaxAmount.Text) > 0)
                                                {
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[1].Value = txtLedgerCodeSertax.Text;
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[2].Value = txtLedgerNameSertax.Text;
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[3].Value = txtSerTaxAmount.Text;
                                                    GrdCashPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                                    GrdCashPayment.Rows.Add();
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[1].Value = txtLedgerCodeSerCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[2].Value = txtLedgerNameSerCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[3].Value = txtSerCessAmount.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                                    GrdCashPayment.Rows.Add();
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[1].Value = txtLedgerCodeSerShCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[2].Value = txtLedgerNameSerShCess.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[3].Value = txtSerShCessAmount.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                                }
                                            }
                                            if (chkSaleTaxEligible.Checked == true)
                                            {
                                                if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                                {
                                                    GrdCashPayment.Rows.Add();
                                                    GrdCashPayment.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdCashPayment.Rows[e.RowIndex + 3].Cells[1].Value = txtLedgeCodeSaleTax.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 3].Cells[2].Value = txtLedgeNameSaleTax.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 3].Cells[3].Value = TxtSTAmt.Text;
                                                    GrdCashPayment.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";

                                                }
                                            }

                                        }
                                    }
                                    else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                                    {


                                        GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                        GrdCashPayment.Rows[e.RowIndex].Cells[1].Value = TxtPaidByCode.Text;
                                        GrdCashPayment.Rows[e.RowIndex].Cells[2].Value = TxtPaidByName.Text;
                                        GrdCashPayment.Rows[e.RowIndex].Cells[4].Value = TxtNetTot.Text;
                                        GrdCashPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";

                                        if (Convert.ToDouble(TxtTDSAmt.Text) > 0)
                                        {
                                            GrdCashPayment.Rows.Add();
                                            GrdCashPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdCashPayment.Rows[e.RowIndex + 1].Cells[1].Value = TxtPaidByCode.Text;
                                            GrdCashPayment.Rows[e.RowIndex + 1].Cells[2].Value = TxtPaidByName.Text;
                                            GrdCashPayment.Rows[e.RowIndex + 1].Cells[3].Value = TxtTDSAmt.Text;
                                            GrdCashPayment.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdCashPayment.Rows.Add();
                                            GrdCashPayment.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "TO";
                                            GrdCashPayment.Rows[e.RowIndex + 2].Cells[1].Value = txtTdsAccCode.Text;
                                            GrdCashPayment.Rows[e.RowIndex + 2].Cells[2].Value = txtTdsAccName.Text;
                                            GrdCashPayment.Rows[e.RowIndex + 2].Cells[4].Value = TxtTDSAmt.Text;
                                            GrdCashPayment.Rows[e.RowIndex + 2].Cells[3].Value = "0.00";
                                        }
                                        double dblgrandtotal = 0;

                                        dblgrandtotal = Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text);
                                        if (ChkEdEligible.Checked == false)
                                        {
                                            dblgrandtotal = dblgrandtotal + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                        }
                                        if (ChkServiceEligible.Checked == false)
                                        {
                                            dblgrandtotal = dblgrandtotal + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text);
                                        }
                                        if (chkSaleTaxEligible.Checked == false)
                                        {
                                            dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtSTAmt.Text);
                                        }


                                    }
                                    else
                                    {
                                        MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                        GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                                    }
                                }
                            }
                    }
                   
                    else if (e.ColumnIndex == 3)
                    //else if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "" && GrdCashPayment.CurrentCell.ColumnIndex == 5)
                    {
                        Check();
                        string strBillReference = SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "AccYear", MdlAuto.StrAccYear);
                        if (strBillReference == "YES")
                        {
                            if (Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[3].Value) > 0 || Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[4].Value) > 0)
                            {
                                GrpWoBills.Visible = false;
                                GrpBills.Visible = true;
                                grpCostCentre.Visible = false;
                                GrpBills.BringToFront();
                                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    txtAmount.Text = GrdCashPayment.CurrentRow.Cells[3].Value.ToString();
                                }
                                else
                                {
                                    txtAmount.Text = GrdCashPayment.CurrentRow.Cells[4].Value.ToString();
                                }
                                SohwLedgerValue(GrdCashPayment.CurrentRow.Cells[1].Value.ToString());
                                GrdSupplierPayment.Focus();

                                int intbillcount = 0;
                                if (DtDataBills.Rows.Count > 0)
                                {
                                    GrdSupplierPayment.Rows.Clear();

                                    if (DtDataBills.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                        {
                                            if (DtDataBills.Rows[i][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                                            {
                                                GrdSupplierPayment.Rows.Add();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["BillNo"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["BillAmount"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                                GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountPaid"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                                intbillcount = intbillcount + 1;
                                            }
                                        }
                                        CallSubTotal();
                                        //if (GrdSupplierPayment.Rows.Count <= 1)
                                        {
                                            //GrdSupplierPayment.Rows.Clear();
                                            dt = BL.SelectCashPayments(TxtVocherDate.Text, "Bills", MdlAuto.StrAccYear, "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "");
                                            if (dt.Rows.Count > 0)
                                            {
                                                for (int i = 0; i < dt.Rows.Count; i++)
                                                {
                                                    GrdSupplierPayment.Rows.Add();
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = "Against Ref.";
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                                    GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                                    intbillcount = intbillcount + 1;
                                                }



                                                //SubTotalBillWise();
                                            }
                                            else
                                            {
                                                //GrdSupplierPayment.Rows.Clear();
                                                GrdSupplierPayment.Rows.Add();
                                                GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = "New Ref.";
                                                GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = "Advance";
                                                GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = "";
                                                GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = "0.00";
                                                GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = "0.00";
                                                GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = "Debit";
                                                GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = "";
                                            }

                                        }
                                    }
                                }
                                else
                                {

                                    GrdSupplierPayment.Rows.Clear();
                                    dt = BL.SelectCashPayments(TxtVocherDate.Text, "Bills", MdlAuto.StrAccYear, "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "");
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdSupplierPayment.Rows.Add();
                                            GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                            GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                        }



                                        //SubTotalBillWise();
                                    }
                                    else
                                    {
                                        //GrdSupplierPayment.Rows.Clear();
                                        GrdSupplierPayment.Rows.Add();
                                        GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
                                        GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
                                        GrdSupplierPayment.Rows[0].Cells[2].Value = "";
                                        GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                                        GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
                                        GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
                                        GrdSupplierPayment.Rows[0].Cells[10].Value = "";
                                    }
                                }
                            }
                        }
                    }

                    if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[3].Value) > 0 && (e.ColumnIndex == 3))//&& GrdCashPayment.CurrentCell.ColumnIndex == 6)
                    {
                        String CostCenterApplicable;
                        CostCenterApplicable = SW.SWGet_NameTwo("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                        if (CostCenterApplicable != "YES")
                        {
                            return;
                        }
                        DataTable dts = new DataTable();
                        dts = BL.SelectExpenseJournal(GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "");
                        if (dts.Rows.Count > 0)
                        {

                            GrpWoBills.Visible = false;
                            GrpBills.Visible = false;
                            grpCostCentre.Visible = true;
                            grpCostCentre.BringToFront();
                            int intRow = 0;
                            txtCostCenterAmount.Text = GrdCashPayment.CurrentRow.Cells[3].Value.ToString();
                            if (DtCostCenter.Rows.Count > 0)
                            {
                                GrdCostCenter.Rows.Clear();
                                for (int i = 0; i < DtCostCenter.Rows.Count; i++)
                                {
                                    if (DtCostCenter.Rows[i][1].ToString() == GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                                    {
                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[intRow].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                                        GrdCostCenter.Rows[intRow].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                                        intRow = intRow + 1;
                                    }
                                }
                                if (GrdCostCenter.Rows.Count <= 1)
                                {
                                    dt = BL.SelectCashPayments(TxtVocherNo.Text, "SelectCostCenter", MdlAuto.StrAccYear, "", "", Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value), TxtLocationCode.Text);
                                    GrdCostCenter.Rows.Clear();
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdCostCenter.Rows.Add();
                                            GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                            GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                            GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                            GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCenter.Rows[i].Cells[4].Value = "0.00";

                                        }
                                    }
                                }
                            }
                            else
                            {
                                dt = BL.SelectCashPayments(TxtVocherNo.Text, "SelectCostCenter", MdlAuto.StrAccYear, "", "", Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value), TxtLocationCode.Text);
                                GrdCostCenter.Rows.Clear();
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                        GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                        GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[i].Cells[4].Value = "0.00";

                                    }
                                }
                            }
                        }
                    }



                }



                int count = 0;
                CurrentRow = GrdCashPayment.CurrentRow.Index;
                //int count1 = 0;
                count = GrdCashPayment.Rows.Count;
                CalculateNetTotal();
                CalculateDifference();
                Check();

            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashPayment_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            AccountTotalCal();
        }

        private void txtServiceValue_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAdvance_Validated(object sender, EventArgs e)
        {
            Digit();
            if (txtServiceValue.Text != "")
            {
                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtAdvance.Text)).ToString();
            }
            CalculateNetTotal();
        }

        private void TxtAdvance_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSubTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtSubTotal.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtServiceValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtServiceValue.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAdvance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtAdvance.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashPayment_CellLeave_1(object sender, DataGridViewCellEventArgs e)
        {
            LblRowInsert.Visible = false;
            if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "TO")
            {
                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "")
                {
                    GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdCashPayment.CurrentRow.Cells[4].ReadOnly = false;
                }
                else
                {
                    GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            else if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[0].Value) == "BY")
            {
                if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) != "")
                {
                    GrdCashPayment.CurrentRow.Cells[3].ReadOnly = false;
                    GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdCashPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdCashPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            SubTotal();
            AccountTotalCal();

        }

        private void TxtTDSPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtLocCode_Enter(object sender, EventArgs e)
        {
            if (txtLocCode.Text == "Press F1 For Help")
            {
                txtLocCode.Text = "";
                txtLocCode.ForeColor = Color.Black;
            }
        }

        private void txtLocCode_Leave(object sender, EventArgs e)
        {
            if (txtLocCode.Text.Length == 0)
            {
                txtLocCode.Text = "Press F1 For Help";
                txtLocCode.ForeColor = Color.LightGray;
            }
        }

        private void txtsAccname_Enter(object sender, EventArgs e)
        {

            if (txtsAccname.Text == "Press F1 For Help")
            {
                txtsAccname.Text = "";
                txtsAccname.ForeColor = Color.Black;
            }
        }

        private void txtsAccname_Leave(object sender, EventArgs e)
        {
            if (txtsAccname.Text.Length == 0)
            {
                txtsAccname.Text = "Press F1 For Help";
                txtsAccname.ForeColor = Color.LightGray;
            }
        }

        private void txtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void TxtVoucherDate_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("voucher");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}

        }
        private void Emp()
        {
            if (txtLocCode.Text == "Press F1 For Help")
            {
                txtLocCode.Text = "";
            }
            if (TxtSVocherNo.Text == "Press F1 For Help")
            {
                TxtSVocherNo.Text = "";
            }

            if (txtsAccname.Text == "Press F1 For Help")
            {
                txtsAccname.Text = "";
            }

        }
        private void Emp1()
        {
            if (txtLocCode.Text == "")
            {
                txtLocCode.ForeColor = Color.Gray;
                txtLocCode.Text = "Press F1 For Help";
                this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);

            }
            if (TxtSVocherNo.Text == "")
            {
                TxtSVocherNo.ForeColor = Color.Gray;
                TxtSVocherNo.Text = "Press F1 For Help";
                this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

            }


            if (txtsAccname.Text == "")
            {
                txtsAccname.ForeColor = Color.Gray;
                txtsAccname.Text = "Press F1 For Help";
                this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
                this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);
            }

        }

        private void txtsAccname_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Accounts");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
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

        private void button1_Click(object sender, EventArgs e)
        {

            Emp();
            filter();
            Emp1();
        }
        private void filter()
        {
            try
            {

                DataTable dt1 = new DataTable();
                dt1 = BL.SelectCashPayments(TxtSVocherNo.Text, "Filter", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtsAcccode.Text, txtLocCode.Text);
                GrdSCashPayment.Rows.Clear();
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        GrdSCashPayment.Rows.Add();
                        GrdSCashPayment.Rows[i].Cells[0].Value = dt1.Rows[i]["VoucherNo"].ToString();
                        GrdSCashPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt1.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCashPayment.Rows[i].Cells[2].Value = dt1.Rows[i]["PaidByCode"].ToString();
                        GrdSCashPayment.Rows[i].Cells[3].Value = dt1.Rows[i]["PaidByName"].ToString();
                        GrdSCashPayment.Rows[i].Cells[4].Value = dt1.Rows[i]["AccountCode"].ToString();
                        GrdSCashPayment.Rows[i].Cells[5].Value = dt1.Rows[i]["AccountName"].ToString();
                        GrdSCashPayment.Rows[i].Cells[6].Value = dt1.Rows[i]["TotalAmount"].ToString();
                        GrdSCashPayment.Rows[i].Cells[10].Value = dt1.Rows[i]["LocationCode"].ToString();
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashPayment.Rows[i].Cells[10].Value.ToString());
                        GrdSCashPayment.Rows[i].Cells[7].Value = LocationName;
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

        private void txtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;

                    }
                }
                else if (e.KeyCode == Keys.Back)
                {

                    txtLocCode.Clear();
                    TxtSLocationName.Clear();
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

        private void txtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtLocCode.Clear();
                    TxtSLocationName.Clear();
                }
                //e.Handled = true;
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsAccname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Accounts");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;

                    }
                }
                else if (e.KeyCode == Keys.Back)
                {
                    txtLocCode.Clear();
                    TxtSLocationName.Clear();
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

        private void txtsAccname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Accounts");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtsAcccode.Clear();
                    txtsAccname.Clear();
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

        private void txtTaxableValuePer_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTaxableValuePer_Enter(object sender, EventArgs e)
        {
            txtTaxableValuePer.SelectAll();
        }

        private void txtTaxableValue_Enter(object sender, EventArgs e)
        {
            txtTaxableValue.SelectAll();
        }

        private void txtProviderPer_Enter(object sender, EventArgs e)
        {
            txtProviderPer.SelectAll();
        }

        private void txtProviderValue_Enter(object sender, EventArgs e)
        {
            txtProviderValue.SelectAll();
        }

        private void txtRecipientPer_Enter(object sender, EventArgs e)
        {
            txtRecipientPer.SelectAll();
        }

        private void txtRecipientValue_Enter(object sender, EventArgs e)
        {
            txtRecipientValue.SelectAll();
        }

        private void txtEdPer_Enter(object sender, EventArgs e)
        {
            txtEdPer.SelectAll();
        }

        private void TxtCessPer_Enter(object sender, EventArgs e)
        {
            TxtCessPer.SelectAll();
        }

        private void TxtShCessPer_Enter(object sender, EventArgs e)
        {
            TxtShCessPer.SelectAll();
        }

        private void TxtPackingForwardingAmt_Enter(object sender, EventArgs e)
        {
            TxtPackingForwardingAmt.SelectAll();
        }

        private void TxtFreight_Enter(object sender, EventArgs e)
        {
            TxtFreight.SelectAll();
        }

        private void TxtOtherCharge_Enter(object sender, EventArgs e)
        {
            TxtOtherCharge.SelectAll();
        }

        private void TxtDiscountAmt_Enter(object sender, EventArgs e)
        {
            TxtDiscountAmt.SelectAll();
        }

        private void TxtTotTax_Enter(object sender, EventArgs e)
        {
            TxtTotTax.SelectAll();
        }

        private void TxtGrandTot_Enter(object sender, EventArgs e)
        {
            TxtGrandTot.SelectAll();
        }

        private void txtEdAmount_Enter(object sender, EventArgs e)
        {
            txtEdAmount.SelectAll();
        }

        private void TxtCessAmt_Enter(object sender, EventArgs e)
        {
            TxtCessAmt.SelectAll();
        }

        private void TxtShCessAmt_Enter(object sender, EventArgs e)
        {
            TxtShCessAmt.SelectAll();
        }

        private void TxtSTPer_Enter(object sender, EventArgs e)
        {
            TxtSTPer.SelectAll();
        }

        private void TxtSTAmt_Enter(object sender, EventArgs e)
        {
            TxtSTAmt.SelectAll();
        }

        private void txtSerTaxPer_Enter(object sender, EventArgs e)
        {
            txtSerTaxPer.SelectAll();
        }

        private void txtSerCessPer_Enter(object sender, EventArgs e)
        {
            txtSerCessPer.SelectAll();
        }

        private void txtSerShCessPer_Enter(object sender, EventArgs e)
        {
            txtSerShCessPer.SelectAll();
        }

        private void txtSerTaxAmount_Enter(object sender, EventArgs e)
        {
            txtSerTaxAmount.SelectAll();
        }

        private void txtSerCessAmount_Enter(object sender, EventArgs e)
        {
            txtSerCessAmount.SelectAll();
        }

        private void txtSerShCessAmount_Enter(object sender, EventArgs e)
        {
            txtSerShCessAmount.SelectAll();
        }

        private void txtTds30kvalue_Enter(object sender, EventArgs e)
        {
            txtTds30kvalue.SelectAll();
        }

        private void txtTdsAdvance_Enter(object sender, EventArgs e)
        {
            txtTdsAdvance.SelectAll();
        }

        private void txttransporter_Enter(object sender, EventArgs e)
        {
            txttransporter.SelectAll();
        }

        private void txtMaterial_Enter(object sender, EventArgs e)
        {
            txtMaterial.SelectAll();
        }

        private void txtServiceTaxAmt_Enter(object sender, EventArgs e)
        {
            txtServiceTaxAmt.SelectAll();
        }

        private void txtOthers_Enter(object sender, EventArgs e)
        {
            txtOthers.SelectAll();
        }

        private void txtTdsValue_Enter(object sender, EventArgs e)
        {
            txtTdsValue.SelectAll();
        }

        private void TxtTDSPer_Enter(object sender, EventArgs e)
        {
            TxtTDSPer.SelectAll();
        }

        private void TxtTDSAmt_Enter(object sender, EventArgs e)
        {
            TxtTDSAmt.SelectAll();
        }

        private void TxtSubTotal_Leave(object sender, EventArgs e)
        {
            ZeroValue();
            if (StrAction == "Save")
            {
                if (Convert.ToDouble(TxtAdvance.Text) + Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) > 19999)
                {
                    MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                    TxtSubTotal.Text = "0.0";
                    return;
                }
            }
        }



        private void txtServiceValue_Enter(object sender, EventArgs e)
        {
            txtServiceValue.SelectAll();
        }

        private void txtServiceValue_Leave(object sender, EventArgs e)
        {
            ZeroValue();
            if (Convert.ToDouble(TxtAdvance.Text) + Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) > 19999)
            {
                MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                txtServiceValue.Text = "0.0";
                return;
            }   
        }

        private void TxtAdvance_Leave(object sender, EventArgs e)
        {
            ZeroValue();
            if (Convert.ToDouble(TxtAdvance.Text) + Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) > 19999)
            {
                MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                TxtAdvance.Text="0.0";
                return;
            }   
        }

        


        private void TxtAdvance_Enter(object sender, EventArgs e)
        {
            TxtAdvance.SelectAll();
        }

        private void TxtSubTotal_Enter(object sender, EventArgs e)
        {
            TxtSubTotal.SelectAll();
        }

        private void txtTdsAccCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTdsAccCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("TDSAccount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTdsAccCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);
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

        private void txtTdsAccCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("TDSAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashPayments");
                    FrmV.Show(this);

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

        private void GrdSupplierPayment_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSupplierPayment.CurrentRow.Cells[0].Value == "Against Ref.")
            {
                GrdSupplierPayment.CurrentRow.Cells[1].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[2].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[3].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[4].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[7].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[8].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[9].ReadOnly = true; 
            }
            else
            {
                GrdSupplierPayment.CurrentRow.Cells[1].ReadOnly = false;
                GrdSupplierPayment.CurrentRow.Cells[2].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[6].ReadOnly = false;
                GrdSupplierPayment.CurrentRow.Cells[3].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[4].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[7].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[8].ReadOnly = true;
                GrdSupplierPayment.CurrentRow.Cells[9].ReadOnly = true; 

            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtLocCode.ForeColor = Color.Gray;
                txtLocCode.Text = "Press F1 For Help";
                this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);
                TxtSVocherNo.ForeColor = Color.Gray;
                TxtSVocherNo.Text = "Press F1 For Help";
                this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);
                txtsAccname.ForeColor = Color.Gray;
                txtsAccname.Text = "Press F1 For Help";
                this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
                this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);
                FillGrid("");
                TxtSLocationName.Clear();
                TxtsAcccode.Clear();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPayment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == (int)Keys.Space)
                {

                    if (GrdSupplierPayment.CurrentCell.ColumnIndex == 5)
                    {
                        if (Convert.ToBoolean(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value) == true)
                        {
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value = false;
                        }
                        else
                        {
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value = true;
                        }
                        GrdSupplierPayment.EndEdit();
                        //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount.Text));

                    }

                    if (GrdSupplierPayment.CurrentCell.ColumnIndex == 5)
                    {
                        int SelectVal = 0;
                        SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value);
                        if (SelectVal == 1)
                        {
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value));
                        }

                        CallSubTotal();
                        CalculateDifference();
                        if (TxtTotalAmount1.Text == "") TxtTotalAmount.Text = "0.00";
                        if (txtAmount.Text == "") txtAmount.Text = "0.00";

                        if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)))
                        {
                            if ((Convert.ToDouble(TxtTotalAmount1.Text) > Convert.ToDouble(txtAmount.Text)))
                            {
                                MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);

                            }
                        }
                    }
                }

                if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value)))
                {
                    if (Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[1].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[2].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[3].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[7].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = true;
                    }
                    else
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[1].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[2].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[3].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[7].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = false;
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

        private void AutoFillTDSValue(string PartyCode)
        {
            
                DataTable dtservice = new DataTable();
                dtservice = BL.SelectPurDetails(PartyCode, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "","","","","");
                if (dtservice.Rows.Count > 0)
                {
                    string TDSAffected = "";
                    string TDSCategory = "";
                    if (dtservice.Rows[0]["TDSAffected"].ToString() != "")
                    {
                        TDSAffected = dtservice.Rows[0]["TDSAffected"].ToString();
                    }
                    cmbtds.Text = TDSAffected.ToString();
                    if (TDSAffected == "YES")
                    {
                        if (dtservice.Rows[0]["TDSCategory"].ToString() != "")
                        {
                            TDSCategory = dtservice.Rows[0]["TDSCategory"].ToString();
                        }
                        DataTable DtTds = new DataTable();
                        DtTds = BL.SelectPurDetails(TDSCategory, "TDSTypeCode", MdlAuto.StrAccYear, "", "", "", "", "", "", "");

                        if (DtTds.Rows.Count > 0)
                        {
                            txtTdsTypeCode.Text = DtTds.Rows[0]["TDSTypeCode"].ToString();
                            txtTdsTypeName.Text = DtTds.Rows[0]["TDSTypeName"].ToString();
                            txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text)).ToString();
                            dt = BL.SelectExpenseJournal(PartyCode, "Company", MdlAuto.StrAccYear, "", "", "");
                            if (dt.Rows.Count > 0)
                            {

                                if (dt.Rows[0]["Company"].ToString() != "")
                                {
                                    if (dt.Rows[0]["Company"].ToString() == "Company")
                                    {
                                        DataTable dt1 = new DataTable();
                                        dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "");
                                        if (dt1.Rows.Count > 0)
                                        {
                                            TxtTDSPer.Text = dt1.Rows[0]["Company"].ToString();
                                            txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                            txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);
                                        }

                                    }
                                    else if (dt.Rows[0]["Company"].ToString() == "Firm")
                                    {
                                        DataTable dt1 = new DataTable();
                                        dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "");
                                        if (dt1.Rows.Count > 0)
                                        {

                                            TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                            txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                            txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);
                                        }

                                    }
                                    else if (dt.Rows[0]["Company"].ToString() == "Individual")
                                    {
                                        DataTable dt1 = new DataTable();
                                        dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "");
                                        if (dt1.Rows.Count > 0)
                                        {
                                            TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                            txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                            txtTdsAccName.Text = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString(), "AccYear", MdlAuto.StrAccYear);

                                        }

                                    }
                                }

                            }
                        }
                    }
                }


        
        }

        private void GrdSupplierPayment_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 6)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 1)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                }
                else
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = "0.00";
                }
            }


            string RefType = Convert.ToString(GrdSupplierPayment.Rows[e.RowIndex].Cells[0].Value);
            if (RefType == "New Ref.")
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value = "Debit";
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;

               // GrdSupplierPayment.Rows[e.RowIndex].Cells[2].Value = TxtVocherDate.Text;
                GrdSupplierPayment.Rows[e.RowIndex].Cells[2].ReadOnly = false;

                if (e.ColumnIndex == 3)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value = GrdSupplierPayment.Rows[e.RowIndex].Cells[3].Value;
                    CalculateDifference();
                }
            }

            else if (RefType == "Against Ref.")
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;
          
            }
          
                if (e.ColumnIndex == 1)
                {
                    DataTable Dt = new DataTable();
                    if (!string.IsNullOrEmpty(GrdCashPayment.CurrentRow.Cells[1].Value.ToString()))
                    {
                        Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", GrdCashPayment.CurrentRow.Cells[1].Value.ToString(), "", GrdSupplierPayment.CurrentRow.Cells[1].Value.ToString());
                        if (Dt.Rows.Count > 0)
                        {
                            MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                            GrdSupplierPayment.CurrentRow.Cells[1].Value = "";
                        }
                    }

                }
           


        }

        private void GrdSupplierPayment_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
             if (e.ColumnIndex == 5)
            {
                
                bool SelectVal = Convert.ToBoolean(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == true)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                }

                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                   // GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount.Text));
                }
                if (TxtTotalAmount1.Text == "") TxtTotalAmount.Text = "0.00";
                if (txtAmount.Text == "") txtAmount.Text = "0.00";
                CallSubTotal();
                CalculateDifference();


                if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value)))
                {
                    if ((Convert.ToDouble(TxtTotalAmount1.Text) > Convert.ToDouble(txtAmount.Text)))
                    {
                        MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                       
                    }
                }

            }
        }

       

        private void GrdSupplierPayment_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
             if (e.ColumnIndex == 5)
            {
                //GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text));
                CallSubTotal();
                CalculateDifference();

            }
        }

        private void GrdSupplierPayment_CellMouseUp(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 0)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = "0.00";
                }
                /*else
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                    {
                        //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                        SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value));
                    }
                }*/


                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                   // GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text));
                }


                CallSubTotal();
                CalculateDifference();

            }
            
        }

        private void txtTds30kvalue_KeyPress(object sender, KeyPressEventArgs e)
        {
            txtTds30kvalue.SelectAll();
        }

        private void txtTdsAdvance_KeyPress(object sender, KeyPressEventArgs e)
        {
            txtTdsAdvance.SelectAll();
        }

        private void txttransporter_KeyPress(object sender, KeyPressEventArgs e)
        {
            txttransporter.SelectAll();
        }

        private void txtMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            txtMaterial.SelectAll();
        }

        private void txtServiceTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            txtSerTaxAmount.SelectAll();
        }

        private void txtOthers_KeyPress(object sender, KeyPressEventArgs e)
        {
            txtOthers.SelectAll();
        }

        private void TxtOtherCharge_KeyPress(object sender, KeyPressEventArgs e)
        {
            TxtOtherCharge.SelectAll();
        }

        private void TxtDiscountAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            TxtDiscountAmt.SelectAll();
        }

        private void TxtPackingForwardingAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            TxtPackingForwardingAmt.SelectAll();
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            TxtFreight.SelectAll();
        }

        private void CalculateDifference()
        {
            try
            {
                double dblTotal = 0;
                double CrTotal = 0;
                double NewReffTotal = 0;

                if (TxtTotCredit.Text == "") TxtTotCredit.Text = "0";
                if (TxtDebit.Text == "") TxtDebit.Text = "0";
                if (TxtDiffCrDr.Text == "") TxtDiffCrDr.Text = "0";
                if (txtLedgerValue.Text == "") txtLedgerValue.Text = "0";

                if (GrdSupplierPayment.Rows.Count > 1)
                {
                    for (int i = 0; i < GrdSupplierPayment.Rows.Count - 1; i++)
                    {
                        if (!string.IsNullOrEmpty(GrdSupplierPayment.Rows[i].Cells[1].Value.ToString()) && !string.IsNullOrEmpty(GrdSupplierPayment.Rows[i].Cells[9].Value.ToString()))
                        {
                            if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value) > 0)
                            {
                                if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Credit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "Against Ref.")
                                {
                                    CrTotal = CrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                                }

                                else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "Against Ref.")
                                {
                                    dblTotal = dblTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                                }
                                else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                                {
                                    NewReffTotal = NewReffTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                                }
                            }
                        }
                    }
                }

                TxtTotCredit.Text = Math.Round(CrTotal,2).ToString();
                TxtDebit.Text = Math.Round((dblTotal + NewReffTotal),2).ToString();
                TxtDiffCrDr.Text = Math.Round((Convert.ToDouble(TxtTotCredit.Text) - Convert.ToDouble(TxtDebit.Text)),2).ToString();
                TxtDifference.Text = Math.Round((Convert.ToDouble(txtLedgerValue.Text) - Convert.ToDouble(TxtDiffCrDr.Text)),2).ToString();

            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool ChkInnerQty()
        {
            bool ChkQty = true;
            string AccCode, Status;
            for (int i = 0; i < GrdCashPayment.Rows.Count - 1; i++)
            {

                AccCode = Convert.ToString(GrdCashPayment.Rows[i].Cells[1].Value);
                 
                Status = Convert.ToString(SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                if (Status == "YES")
                {
                    ChkQty = false;
                    int intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == AccCode ) //GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                            {
                                ChkQty = true;
                                intCount = 0;
                                return ChkQty;
                            }

                            intCount -= 1;
                        }
                    }

                    if (ChkQty == false)
                    {
                        MessageBox.Show("Bill Refference Should Not Be Empty", SW.strCompanyName);
                        return ChkQty = false;
                    }
                }

                Status = "";
                Status = Convert.ToString(SW.SWGet_NameTwo("CostCentreApplicable", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                if (Status == "YES")
                {

                    ChkQty = false;
                    
                    int intCount = DtCostCenter.Rows.Count;

                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtCostCenter.Rows[intCount - 1][1].ToString() == AccCode )// GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
                            {
                                ChkQty = true;
                                intCount = 0;
                                return ChkQty;
                            }

                            intCount -= 1;
                        }
                    }

                    if (ChkQty == false)
                    {
                        MessageBox.Show("Cost Center Should Not Be Empty", SW.strCompanyName);
                        return ChkQty = false;
                    }
                }

            }

            return ChkQty;
        }
        private void Cleartext()
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtVocherDate.Clear();
            TxtVocherNo.Clear();
            txtCodeGen.Clear();
            TxtAccountYear.Clear();
            TxtClosebalance.Clear();
            TxtSubTotal.Clear();
            TxtNetTot.Clear();
            TxtRndAmt.Clear();
            txtServiceValue.Clear();
            TxtAdvance.Clear();
            TxtAmountWords.Clear();
            TxtCancelReason.Clear();
            txtNarration.Clear();
            TxtPaidByCode.Clear();
            TxtPaidByName.Clear();
            TxtTotalCredit.Clear();
            TxtTotalDebit.Clear();
            
            

        }

        private void ClearControl()
        {
            txtServicetaxDescription.Text = "";
            txtServicetaxCode.Text = "";
            txtSerTaxPer.Text = "0.00";
            txtSerTaxAmount.Text = "0.00";
            txtSerCessPer.Text = "0.00";
            txtSerCessAmount.Text = "0.00";
            txtSerShCessPer.Text = "0.00";
            txtSerShCessAmount.Text = "0.00";
            txtLedgerCodeSertax.Text = "";
            txtLedgerNameSertax.Text = "";
            txtLedgerCodeSerCess.Text = "";
            txtLedgerNameSerCess.Text = "";
            txtLedgerCodeSerShCess.Text = "";
            txtLedgerNameSerShCess.Text = "";
            txtTaxableValuePer.Text = "0.00";
            txtTaxableValue.Text = "0.00";
            txtRecipientPer.Text = "0.00";
            txtRecipientValue.Text = "0.00";
            txtProviderPer.Text = "0.00";
            txtProviderValue.Text = "0.00";
            cmbSeriveType.SelectedIndex = -1;
            txtExciseTaxName.Text = "";
            txtExcisetaxCode.Text = "";
            txtEdPer.Text = "0.00";
            txtEdAmount.Text = "0.00";
            TxtCessPer.Text = "0.00";
            TxtCessAmt.Text = "0.00";
            TxtShCessPer.Text = "0.00";
            TxtShCessAmt.Text = "0.00";
            txtLedgeCodeExcise.Text = "";
            txtLedgeNameExcise.Text = "";
            txtLedgeCodeCess.Text = "";
            txtLedgeNameCess.Text = "";
            txtLedgeCodeShCess.Text = "";
            txtLedgeNameShCess.Text = "";
            CmbSTType.Text = "";
            txtSaleTaxName.Text = "";
            txtSaleTaxCode.Text = "";
            TxtSTPer.Text = "0.00";
            TxtSTAmt.Text = "0.00";
            txtLedgeNameSaleTax.Text = "";
            txtLedgeCodeSaleTax.Text = "";
            cmbtds.Text = "";
            txtTdsTypeCode.Text = "";
            txtTdsTypeName.Text = "";
            txtTdsValue.Text = "0.00";
            TxtTDSPer.Text = "0.00";
            TxtTDSAmt.Text = "0.00";
            txtTdsAccCode.Text = "";
            txtTdsAccName.Text = "";
        }


        private void SohwLedgerValue(string AccountCode)
        {
            txtFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txtToDt.Text).ToString("MM/dd/yyyy")) == false)
            {
                txtToDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }
            txtLedgerValue.Text = "";

            DataTable dt = new DataTable();

            dt = BL.SelectLedgerValue(TxtAccountYear.Text, "AccountMonth", AccountCode, Convert.ToDateTime(txtFromDt.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtToDt.Text).ToString("MM/dd/yyyy"), "MonthWise","");
            if (dt.Rows.Count > 0)
            {
                txtLedgerValue.Text = dt.Rows[0]["Value"].ToString();

            }
        }

        private void AutoFillServiceValue(string PartyCode)
        {

                DataTable dtservice = new DataTable();
                dtservice = BL.SelectPurDetails(PartyCode, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "","","","","");
                if (dtservice.Rows.Count > 0)
                {
                    string SerTaxAffected = "";
                    string SerCategory = "";
                    if (dtservice.Rows[0]["ServiceTaxAffected"].ToString() != "")
                    {
                        SerTaxAffected = dtservice.Rows[0]["ServiceTaxAffected"].ToString();
                    }
                    txtServiceTaxApplicable.Text = SerTaxAffected.ToString();
                
                    if (SerTaxAffected == "YES")
                    {
                        if (dtservice.Rows[0]["ServiceTaxCategory"].ToString() != "")
                        {
                            SerCategory = dtservice.Rows[0]["ServiceTaxCategory"].ToString();
                        }

                        cmbSeriveType.Text = SerCategory.ToString();
                    }
                }
                else
                {
                    return;
                }


            dt = BL.SelectExpenseJournal(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
            if (cmbSeriveType.Text == "")
            {
                txtTaxableValuePer.Text = "0.00";
                txtProviderPer.Text = "0.00";
                txtRecipientPer.Text = "0.00";
            }
            if (txtServiceValue.Text != "")
            {
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                    {
                        txtTaxableValuePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtTaxableValuePer.Text = "0.00";
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text)).ToString();
                    }
                    if (dt.Rows[0]["Provider"].ToString() != "")
                    {
                        txtProviderPer.Text = Convert.ToDouble(dt.Rows[0]["Provider"].ToString()).ToString();
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Provider"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtProviderPer.Text = "0.00";
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }
                    if (dt.Rows[0]["Receipent"].ToString() != "")
                    {
                        txtRecipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtRecipientPer.Text = "0.00";
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }

                }
            }    
        }

        private void ZeroValue()
        {
            if (TxtAdvance.Text == "") TxtAdvance.Text = "0.0";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.0";
            if (txtServiceValue.Text == "") txtServiceValue.Text = "0.0";
        }

        private void TdsEnable()
        {
            cmbtds.Enabled = true;
            txtTdsTypeCode.Enabled = true;
            txtTdsTypeName.Enabled = true;
            txtTdsValue.Enabled = true;
            TxtTDSPer.Enabled = true;
            TxtTDSAmt.Enabled = true;
            txtTdsAccCode.Enabled = true;
            txtTdsAccName.Enabled = true;
            linkLabel3.Enabled = true;
        }

        private void GrdCashPayment_Validated(object sender, EventArgs e)
        {
            cmbtds.Text = "";
            txtTdsTypeCode.Text = "";
            txtTdsTypeName.Text = "";
            txtTdsValue.Text = "0.00";
            TxtTDSPer.Text = "0.00";
            TxtTDSAmt.Text = "0.00";
            txtTdsAccCode.Text = "";
            txtTdsAccName.Text = "";
            TdsEnable();
            string PartyCode = "";
            for (int i = 0; i < GrdCashPayment.RowCount - 1; i++)
            {
                string Data =Convert.ToString(GrdCashPayment.Rows[i].Cells[1].Value);
                if (Data.Contains("VC"))
                {
                    PartyCode = GrdCashPayment.Rows[i].Cells[1].Value.ToString();
                    DataTable dtservice = new DataTable();
                    AutoFillServiceValue(PartyCode);
                    dtservice = BL.SelectPurDetails(PartyCode, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dtservice.Rows.Count > 0)
                    {
                        cmbtds.Enabled = false;
                        txtTdsTypeCode.Enabled = false;
                        txtTdsTypeName.Enabled = false;
                        txtTdsValue.Enabled = false;
                        TxtTDSPer.Enabled = false;
                        TxtTDSAmt.Enabled = false;
                        txtTdsAccCode.Enabled = false;
                        txtTdsAccName.Enabled = false;
                        linkLabel3.Enabled = false;
                        AutoFillTDSValue(PartyCode);
                    }
                }
            }   
        }

        private void linkLabel3_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            cmbtds.Text = "";
            txtTdsTypeCode.Text = "";
            txtTdsTypeName.Text = "";
            txtTdsValue.Text = "0.00";
            TxtTDSPer.Text = "0.00";
            TxtTDSAmt.Text = "0.00";
            txtTdsAccCode.Text = "";
            txtTdsAccName.Text = "";
        }

        private void TxtTotalDebit_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtTotalDebit.Text != "" && TxtClosebalance.Text != "")
                {
                    if (Convert.ToDouble(TxtTotalDebit.Text) > Convert.ToDouble(TxtClosebalance.Text))
                    {
                        MessageBox.Show("Amount in " + "\" " + TxtPaidByCode.Text + "-" + TxtPaidByName.Text + "\"" + " is  InSufficent ", SW.strCompanyName);
                        GrdCashPayment.CurrentRow.Cells[3].Value = 0;
                        return;
                    }
                }
            }

        }
        private void Check()
        {
            
            int AccoutCount = 0;
            if (GrdCashPayment.CurrentRow.Cells[0].Value == "BY")
            {
                DataTable dt1 = new DataTable();
                dt1 = BL.SelectCashPayments("", "Check", MdlAuto.StrAccYear, "", "", "", "");
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) == dt1.Rows[i]["AccCode"].ToString())
                        {
                            AccoutCount = AccoutCount + 1;
                        }

                    }
                }
                if (AccoutCount != 1)
                {
                    if (Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[3].Value) > 19999)
                    {
                        MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                       // GrdCashPayment.CurrentRow.Cells[3].Value = 0;
                        for (int i = 0; i < GrdCashPayment.Rows.Count - 1; i++)
                        {

                            GrdCashPayment.Rows[i].Cells[3].Value = 0;
                            GrdCashPayment.Rows[i].Cells[4].Value = 0;
                        }
                        return;
                    }
                }
            }
            else
            {
                DataTable dt1 = new DataTable();
                dt1 = BL.SelectCashPayments("", "Check", MdlAuto.StrAccYear, "", "", "", "");
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        if (Convert.ToString(GrdCashPayment.CurrentRow.Cells[1].Value) == dt1.Rows[i]["AccCode"].ToString())
                        {
                            AccoutCount = AccoutCount + 1;
                        }

                    }
                }
                if (AccoutCount != 1)
                {
                    if (Convert.ToDouble(GrdCashPayment.CurrentRow.Cells[4].Value) > 19999)
                    {
                        MessageBox.Show("Cash Payment Allowed Only Rs . 19999", SW.strCompanyName);
                        GrdCashPayment.CurrentRow.Cells[4].Value = 0;
                        for (int i = 0; i < GrdCashPayment.Rows.Count - 1; i++)
                        {

                            GrdCashPayment.Rows[i].Cells[3].Value = 0;
                           GrdCashPayment.Rows[i].Cells[4].Value = 0;
                        }
                        return;
                    }
                }
             
            }
            
            
        }

        private void label39_Click(object sender, EventArgs e)
        {

        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Cash Payment");
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP5.Enabled = false;
            string Cash = VoucherNo;
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_CashPaymentHt", "VoucherNo", VoucherNo);
            TxtVocherNo.Text = Cash.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            txtCodeGen.Text = SW.SWGet_Name("Codegen", "Tbl_CashPaymentHt", "VoucherNo", Cash);
            DisplayHeaderTable(Cash, "SelectHd");
            DisplayDtTable(Cash, "SelectDt");
            dtBillLoad = new DataTable();
            dtBillLoad = BL.SelectCashPayments(VoucherNo, "SelectDtBill", "", "", "", "", TxtLocationCode.Text);
            DtDataBills = dtBillLoad;
            DtCostCenter = new DataTable();
            DtCostCenter = BL.SelectCashPayments(VoucherNo, "SelectPaymentCost", "", "", "", "", TxtLocationCode.Text);
            TbCtrlCashReceipts.SelectedTab = Add;
            TxtPaidByCode.Focus();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void txtNarration_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
          
        }

        private void txtNarration_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
          
        }

        private void txtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "CashPaymentLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    txtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GrdCashPayment.Rows[0].Cells[1].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value)))
                    {
                        string Acccode = Convert.ToString(GrdCashPayment.Rows[0].Cells[1].Value);
                        Dt = BL.SelectNarration("", "CashPaymentLastLedger", Acccode);
                        if (Dt.Rows.Count > 0)
                        {
                            txtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                        }
                        else
                        {
                            txtNarration.Text = "";
                        }
                    }
                    else
                    {
                        txtNarration.Text = "";
                    }
                }
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlCashReceipts, e);
            base.OnKeyDown(e);
            
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void txtNarration_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdCashPayment_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            string val;
            if (e.RowIndex != -1)
            {
                //val = GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].FormattedValue as string;

                //if (e.ColumnIndex == 0 && string.IsNullOrEmpty(val) == false)
                //{
                    //if (GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)

                    if (e.ColumnIndex == 0 && GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdCashPayment.Columns[e.ColumnIndex].Selected = false;
                            GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                            {
                                GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                if (Convert.ToString(GrdCashPayment.Rows[e.RowIndex].Cells[1].Value) != "")
                                {
                                    GrdCashPayment.Rows[e.RowIndex].Cells[1].Value = "";
                                    GrdCashPayment.Rows[e.RowIndex].Cells[2].Value = "";
                                    GrdCashPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                    GrdCashPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                }
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {


                                GrdCashPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                if (Convert.ToString(GrdCashPayment.Rows[e.RowIndex].Cells[1].Value) != "")
                                {
                                    GrdCashPayment.Rows[e.RowIndex].Cells[1].Value = "";
                                    GrdCashPayment.Rows[e.RowIndex].Cells[2].Value = "";
                                    GrdCashPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                    GrdCashPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                }
                                else
                                {
                                    GrdCashPayment.Rows[e.RowIndex].Cells[1].Value = TxtPaidByCode.Text;
                                    GrdCashPayment.Rows[e.RowIndex].Cells[2].Value = TxtPaidByName.Text;
                                    GrdCashPayment.Rows[e.RowIndex].Cells[4].Value = TxtNetTot.Text;
                                    GrdCashPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                }
                            }
                        }
                    }
               // }
            }
        }
    }
}
