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
    public partial class FrmBankPayments : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int _intIncNo;
        string FlagG = "BP";
        int Flag_D_C_BR = 0; // 0 as Debit in New Ref // 1 as Credit in New Ref
        Double PNetTot = 0;
        DataTable dt = new DataTable();
        DataTable DtCostCenter = new DataTable();
        DataTable DtAllocateCostCentre = new DataTable();
        DataTable DtDataBills = new DataTable();
        DataTable DtAllocateBills = new DataTable();
        DataTable BillType = new DataTable();
        DataRow DRowBill;
        String CheckNo = "0";
        int CurrentRow = 0;
        string ChkAccountCode = "";
        string ChkByTo = "";

        public FrmBankPayments()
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
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        FlagG = "BP";
                        TxtVocherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtVocherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                            string strmaxdate = "";
                            strmaxdate = SW.SWGetMaxDate("Tbl_BankPaymentHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "", "");
                            if (strmaxdate.ToString() != "")
                                TxtVocherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                        }
                        txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");

                        if (MdlAuto.AccSerialNo == 0)
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            _intIncNo = SW.SWGetMaxCode1("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        //_intIncNo = SW.SWGetMaxCodeThree("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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

                            FlagG = "BP";
                            txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                            if (MdlAuto.AccSerialNo == 0)
                            {
                                _intIncNo = SW.SWGetMaxCodeThree("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                _intIncNo = SW.SWGetMaxCode1("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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

        private void Digit()
        {
            if (TxtTotalAmount.Text == "") TxtTotalAmount.Text = "0.00";
            if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";
            if (txtAmount.Text == "") txtAmount.Text = "0.00";
            if (txtCostCenterAmount.Text == "") txtCostCenterAmount.Text = "0.00";
            if (txtCostTotal.Text == "") txtCostTotal.Text = "0.00";
            if (txtTaxableValuePer.Text == "") txtTaxableValuePer.Text = "0.00";
            if (txtTaxableValue.Text == "") txtTaxableValue.Text = "0.00";
            if (txtProviderPer.Text == "") txtProviderPer.Text = "0.00";
            if (txtProviderValue.Text == "") txtProviderValue.Text = "0.00";
            if (txtRecipientPer.Text == "") txtRecipientPer.Text = "0.00";
            if (txtRecipientValue.Text == "") txtRecipientValue.Text = "0.00";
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
            if (TxtOtherCharge.Text == "") TxtOtherCharge.Text = "0.00";
            if (TxtTotTax.Text == "") TxtTotTax.Text = "0.00";
            if (TxtTDSPer.Text == "") TxtTDSPer.Text = "0.00";
            if (TxtTDSAmt.Text == "") TxtTDSAmt.Text = "0.00";
            if (TxtSCAmt.Text == "") TxtSCAmt.Text = "0.00";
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
            if (TxtAdvance.Text == "") TxtAdvance.Text = "0.00";
            if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
            if (txtTdsAdvance.Text == "") txtTdsAdvance.Text = "0.00";
            if (txttransporter.Text == "") txttransporter.Text = "0.00";
            if (txtMaterial.Text == "") txtMaterial.Text = "0.00";
            if (txtOthers.Text == "") txtOthers.Text = "0.00";
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (TxtAdvance.Text == "") TxtAdvance.Text = "0.00";
        }

        private void FrmBankPayments_Load(object sender, EventArgs e)
        {
            DateTime a;
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdBankPayment);
                SW.SWRowHeaderNo(GrdBankPayment);
                SW.SWGridColor(GrdSBankPayment);
                SW.SWRowHeaderNo(GrdSBankPayment);
                SW.SWGridColor(GrdSupplierPayment);
                SW.SWRowHeaderNo(GrdSupplierPayment);
                SW.SWGridColor(GrdCostCentre);
                SW.SWRowHeaderNo(GrdCostCentre);
                SW.SetFunctionalrights("Accounts", "Bank Payment");
                //ChkWoBill.Enabled = true;
                //LblGrdF1.Visible = false;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();


                DTP5.Enabled = true;
                //FillGrid("");
                TxtLocationCode.Focus();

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
                //GrdBankPayment.Rows[0].Cells[0].Value = "BY";

                DtCostCenter = new DataTable();
                DtCostCenter.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("AccCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("LocationCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterName", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("Amount", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtCostCenter.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtDataBills = new DataTable();
                DtDataBills.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("AccCode", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("AgainstRef", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceDate", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceAmount", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("BalanceAmount", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("CheckSelect", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("AmountReceived", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("Balance", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("CrDr", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("VoucherNo2", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtDataBills.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtDataBills.Columns.Add(new DataColumn("BillType", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("DueDays", typeof(int)));

                //  DtDataBills.Columns.Add(new DataColumn("DueDate", typeof(String)));
                Digit();

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);

                EnterLeave();
                CmbPaymentType.SelectedIndex = 0;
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

        private void FrmBankPayments_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmBankPayments_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Bank Payment");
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
                    string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text; //+ "/" + TxtAccountYear.Text;
                    StrAction = "Update";
                    if (MdlAuto.AccountEditable == 0)
                    {
                        if (ChkMovedBills(com, "BP") == false)
                        {
                            return;
                        }
                    }
                    else if (MdlAuto.AccountEditable == 1)
                    {
                        if (ChkMovedBills(com, "BP") == false)
                        {
                            if(SW.ChkAccountsValueUpdate(GrdBankPayment,PNetTot,ChkAccountCode,ChkByTo) == false)
                            {
                                MessageBox.Show("Value " + MdlAuto.Msgdata, SW.strCompanyName);
                                return;
                            }
                        }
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



                if (!string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value)))
                {
                    string SerType = Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value);
                    SerType = SW.SWGet_NameTwo("ServiceTaxAffected", "Tbl_Account", "AccCode", Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value), "AccYear", TxtAccountYear.Text);
                    if (SerType == "YES" && cmbSeriveType.Text == "")
                    {
                        MessageBox.Show("This Acccount Service Tax Mandatory", SW.strCompanyName);
                        return;
                    }

                }

                if (ChkInnerQtyNew() == false)
                {
                    return;
                }
                if (InnerGridChk() == false)
                {
                    return;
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
                        if (SW.SWGridValidate(GrdBankPayment))
                        {
                            DataTable dtbillref = new DataTable();
                            for (int i = 0; i < GrdBankPayment.Rows.Count - 1; i++)
                            {
                                dtbillref = BL.SelectBankPayments(Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value), "BillReference", "", "", "", "", "","");
                                if (dtbillref.Rows.Count > 0)
                                {
                                    String billref = dtbillref.Rows[0]["BillReference"].ToString();
                                    if (billref == "YES")
                                    {

                                        GrdSupplierPayment.Tag = "OSSNOOOOOOOOOO";
                                    }
                                    else
                                    {
                                        GrdSupplierPayment.Tag = "OOOOOOOOOOOOOO";
                                    }
                                }
                                else
                                {
                                    GrdSupplierPayment.Tag = "OOOOOOOOOOOOOO";
                                }

                            }

                            DataTable dtexpenses = new DataTable();
                            for (int i = 0; i < GrdBankPayment.Rows.Count - 1; i++)
                            {
                                dtexpenses = BL.SelectBankPayments(Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), "AccountCategory", "", "", "", "", "","");
                                if (dtexpenses.Rows.Count > 0)
                                {
                                    String cost = dtexpenses.Rows[0]["MainGroup"].ToString();
                                    if (cost == "DIRECT EXPENSES" || cost == "INDIRECT EXPENSES")
                                    {
                                        GrdCostCentre.Tag = "OOOON";
                                    }
                                    else
                                    {
                                        GrdCostCentre.Tag = "OOOOO";
                                    }
                                }
                            }

                            if (SW.SWGridValidateRow(GrdSupplierPayment, 0))
                            {
                                if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                if (TxtTotalCredit.Text == "") TxtTotalCredit.Text = "0.00";
                                if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                {
                                    MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                    return;
                                }

                                if (CmbPaymentType.Text == "RTGS")
                                {
                                    for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
                                    {
                                        if (Convert.ToString(GrdBankPayment.Rows[i].Cells[0].Value) == "BY")
                                        {
                                            string Mode = SW.SWGet_Name("PayMode", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value));
                                            if (Mode != CmbPaymentType.Text && Mode == "RTGS")
                                            {
                                                MessageBox.Show("Payment Type Mismatched");
                                                return;
                                            }
                                        }
                                    }
                                }
                                
                                CalculateBankAmount();
                                CalculateNetTotal();
                                
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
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
        
        private bool ChkMovedBills(String voucherno, string Flag)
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
        private bool InnerGridChk()
        {
            bool ChkQty = true;
            for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
            {
                double Amount = 0.00;
                string AccCode = Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value);
                if (Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value) > 0)
                {
                    Flag_D_C_BR = 0;
                    Amount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                }
                else if (Convert.ToDouble(GrdBankPayment.Rows[i].Cells[4].Value) > 0)
                {
                    Flag_D_C_BR = 1;
                    Amount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[4].Value);
                }

                int intCount = DtDataBills.Rows.Count;
                double totalamount = 0, CrTotal = 0, dblTotal = 0, NewReffTotal = 0, NewReffDebitTotal = 0;

                DataTable dts = new DataTable();
                String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value));

                if (dtbillref == "YES")
                {
                    while (intCount > 0)
                    {

                        if (DtDataBills.Rows[intCount - 1][1].ToString() == AccCode && DtDataBills.Rows[intCount - 1]["CrDr"].ToString() == "Debit" && DtDataBills.Rows[intCount - 1]["AgainstRef"].ToString() == "Against Ref.")
                        {
                            dblTotal = dblTotal + Convert.ToDouble(DtDataBills.Rows[intCount - 1]["AmountReceived"]);
                        }
                        else if (DtDataBills.Rows[intCount - 1][1].ToString() == AccCode && DtDataBills.Rows[intCount - 1]["CrDr"].ToString() == "Credit" && DtDataBills.Rows[intCount - 1]["AgainstRef"].ToString() == "Against Ref.")
                        {
                            CrTotal = CrTotal + Convert.ToDouble(DtDataBills.Rows[intCount - 1]["AmountReceived"]);
                        }
                        else if (DtDataBills.Rows[intCount - 1][1].ToString() == AccCode && DtDataBills.Rows[intCount - 1]["CrDr"].ToString() == "Credit" && DtDataBills.Rows[intCount - 1]["AgainstRef"].ToString() == "New Ref.")
                        {
                            NewReffTotal = NewReffTotal + Convert.ToDouble(DtDataBills.Rows[intCount - 1]["AmountReceived"]);
                        }
                        else if (DtDataBills.Rows[intCount - 1][1].ToString() == AccCode && DtDataBills.Rows[intCount - 1]["CrDr"].ToString() == "Debit" && DtDataBills.Rows[intCount - 1]["AgainstRef"].ToString() == "New Ref.")
                        {
                            NewReffDebitTotal = NewReffDebitTotal + Convert.ToDouble(DtDataBills.Rows[intCount - 1]["AmountReceived"]);
                        }
                        intCount -= 1;
                    }

                    if (Flag_D_C_BR == 0)
                    {
                        totalamount = (((CrTotal - dblTotal) + NewReffDebitTotal) - NewReffTotal);
                    }
                    else
                    {
                        totalamount = (((dblTotal - CrTotal) + NewReffTotal) - NewReffDebitTotal);
                    }
                    if (Math.Round(Amount, 2) != Math.Round(totalamount, 2))
                    {
                        ChkQty = false;
                        MessageBox.Show("Billreference Amount  MisMatched", SW.strCompanyName);
                        goto EndSt;
                    }
                    else
                    {
                        ChkQty = true;
                    }
                }

            }
        EndSt:
            return ChkQty;
        }

        private bool ChkInnerQtyNew()
        {
            bool ChkQty = true;
            string AccCode, Status;
            Double Schqty = 0, SchDtQty = 0;
            for (int i = 0; i < GrdBankPayment.Rows.Count - 1; i++)
            {

                if (Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value) > 0)
                {

                    AccCode = Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value);
                    Schqty = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                    Status = "";
                    Status = Convert.ToString(SW.SWGet_NameTwo("CostCentreApplicable", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                    if (Status == "YES")
                    {
                        string VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text);
                        int inti = 0;
                        int intj = 0;
                        intj = DtCostCenter.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtCostCenter.Rows[inti]["VoucherNo"].ToString() == VoucherNo) & (DtCostCenter.Rows[inti]["AccCode"].ToString() == AccCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DtCostCenter.Rows[inti]["Amount"].ToString());
                                intr += 1;
                            }
                        }

                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Cost Center Should Mismatched in Row ::" + (i + 1), SW.strCompanyName);
                            ChkQty = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }


        End:
            return ChkQty;

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Bank Payment");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdBankPayment.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    SW.SWCntrlsClear(this);
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    Digit();
                    DtDataBills.Clear();
                    DtCostCenter.Clear();
                    TxtLocationCode.Focus();
                    DTP5.Enabled = true;
                    BtnUpdatePayee.Visible = false;
                    ClearControl();
                    ChkAccPayee.Checked = true;
                    TdsEnable();
                    CmbPaymentType.SelectedIndex = 0;
                    TxtCancelReason.Enabled = false;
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
                TxtSVocherNo.Clear();
                //TxtFrom.Clear();
                //TxtTo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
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
                    //case "BankPayment":
                    //    //SW.SWComSearch("select distinct A.VoucherNo,A.VoucherDate,B.CostCenterName,C.LocationName from Tbl_BankPaymentHt A,Tbl_CostCenter B,Tbl_Location C WHERE A.AccountYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = B.LocationCode and A.LocationCode = C.LocationCode", "BankPayment", "A.VoucherNo", "A.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "B.CostCenterName", "Cost Center Name", "C.LocationName", "Location Name", "", "", "", "", "", "", "", 0, "");

                    //    SW.SWComSearch("select distinct A.VoucherNo,A.VoucherDate,A.PaidByCode,A.PaidByName,B.AccountCode,B.AccountName,A.TotalAmount from Tbl_BankPaymentHt A,Tbl_BankPaymentDt B Where A.VoucherNo=B.VoucherNo and A.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "BankPayment", "A.VoucherNo", "A.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "A.PaidByCode", "Paid By Code", "A.PaidByName", "Paid By Name", "B.AccountCode", "Received By Code", "B.AccountName", "Received By Name", "A.TotalAmount", "Total Amount", "", 0, "");
                    //    break;
                    
                    case "Paidacc":
                        SW.SWComSearch("Select Distinct a.AccCode,a.AccName from Tbl_CashBank  as a,Tbl_Account  as b,Tbl_LedgerMappingDt c  where a.acccode=b.acccode and  isnull(inactivestatus,0)=0 and a.Account='Bank A/C' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.AccCode=c.AccCode and c.LocationAccess='" + TxtLocationCode.Text + "'", "Paidacc", "a.AccCode", "a.AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Account":
                      //  SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account where Accyear='" + MdlAuto.StrAccYear + "'", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct c.AccCode,c.AccName,c.AccHead from Tbl_LedgerMappingHd a join Tbl_LedgerMappingDt b on a.LocationCode=b.LocationAccess join Tbl_Account c on b.AccCode=c.AccCode where c.AccYear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0 and a.LocationCode='" + TxtLocationCode.Text + "'", "Account", "c.AccCode", "c.AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;

                    case "Supplier":
                        SW.SWComSearch("select distinct PartyCode,PartyName from viwBillDetails where  BalAmt>0", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CostCentre":
                     //   SW.SWComSearch("select distinct A.LocationCode,B.LocationName,A.StateName from Tbl_CostCenter A,Tbl_Location B where A.LocationCode = B.LocationCode", "CostCentre", "A.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "ASC", "a.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");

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
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='' and Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "SalesTax":
                        if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='' and Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ServiceTax":
                        if (Convert.ToDouble(txtServiceValue.Text) > 0)
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where  Purchase=1", "ServiceTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where  Purchase=1", "ServiceTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "TDSType":
                        SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDSType", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "TDSAccount":
                        SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account as a,Tbl_TDSDt as b where a.acccode=b.account and  isnull(inactivestatus,0)=0 and a.AccYear='" + MdlAuto.StrAccYear + "'", "TDSAccount", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocation":
                        string str = "select distinct a.LocationCode,d.LocationName from Tbl_BankPaymentHt a join Tbl_BankPaymentDt b on a.VoucherNo=b.VoucherNo left join Tbl_BankPaymentBills c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "c.BillNo=" + "'" + txtLocCode.Text + "'";
                        }

                        if (TxtsAcccode.Text != "")
                        {
                            str = str + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str, "SLocation", " a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "BankPayment":
                        string str1 = "select distinct a.VoucherNo,a.VoucherDate from Tbl_BankPaymentHt a join Tbl_BankPaymentDt b on a.VoucherNo=b.VoucherNo left join Tbl_BankPaymentBills c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "c.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtLocCode.Text + "'";
                        }

                        if (TxtsAcccode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str1, "BankPayment", " a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;

                    case "SAccountName":
                        string str2 = "select distinct b.AccountCode,b.AccountName from Tbl_BankPaymentHt a join Tbl_BankPaymentDt b on a.VoucherNo=b.VoucherNo left join Tbl_BankPaymentBills c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and b.ByTo='BY' and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtLocCode.Text + "'";
                        }

                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "c.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SAccountName", "b.AccountCode", "b.AccountName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SBillNo":
                        string str3 = "select distinct c.BillNo,c.BillDate from Tbl_BankPaymentHt a join Tbl_BankPaymentDt b on a.VoucherNo=b.VoucherNo left join Tbl_BankPaymentBills c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and b.ByTo='BY' and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + txtLocCode.Text + "'";
                        }

                        if (TxtsAcccode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str3, "SBillNo", "c.BillNo", "c.BillDate", this, "where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
                    case "BankPayment":
                        TxtSVocherNo.Text = FrmView.listvar;
                        break;

                    case "Paidacc":
                        TxtPaidByCode.Text = FrmView.listvar;
                        TxtPaidByName.Text = FrmView.ListSubVar;
                        Digit();
                        break;

                    case "CostCentre":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        ChkAccPayee.Checked = true;
                        CmbPaymentType.Focus();
                        break;

                    case "Account":

                    int intCount = DtDataBills.Rows.Count;
                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (GrdBankPayment.CurrentRow.Cells[1].Value != null)
                            {
                                if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString())
                                {
                                    DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                                }
                            }

                            intCount -= 1;
                        }
                        CalculateDifference();
                    }
                        int RowCount = GrdBankPayment.RowCount;
                        if (GrdBankPayment.CurrentRow.Index == 0)
                        {
                            txtPayeeName.Text = FrmView.ListSubVar;
                        }
                        if ((GrdBankPayment.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdBankPayment, FrmView.listvar, 1))
                            {
                                RowCount = GrdBankPayment.RowCount;
                                GrdBankPayment.Rows.Add();
                                GrdBankPayment.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdBankPayment.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;

                                //if (CmbPaymentType.Text != "Cheque")
                                //{
                                //    GrdBankPayment.Rows[RowCount - 1].Cells[5].Value = "";
                                //}
                                //else
                                //{
                                //    if (CmbPaymentType.Text == "Cheque")
                                //    {
                                //        GrdBankPayment.Rows[RowCount - 1].Cells[5].Value = CheckNo;
                                //    }
                                //}

                                if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    GrdBankPayment.CurrentRow.Cells[3].Selected = true;
                                    GrdBankPayment.CurrentCell = GrdBankPayment.CurrentRow.Cells[3];
                                }
                                else
                                {
                                    GrdBankPayment.CurrentRow.Cells[4].Selected = true;
                                    GrdBankPayment.CurrentCell = GrdBankPayment.CurrentRow.Cells[4];
                                }
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                            InnerCostDataDel(DtCostCenter);
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdBankPayment, FrmView.listvar, 1))
                            {
                                GrdBankPayment.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdBankPayment.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                if (CmbPaymentType.Text != "Cheque")
                                {
                                    GrdBankPayment.CurrentRow.Cells[5].Value = "";
                                }
                                else
                                {
                                    GrdBankPayment.CurrentRow.Cells[5].Value = CheckNo;
                                }
                                if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    GrdBankPayment.CurrentRow.Cells[3].Selected = true;
                                    GrdBankPayment.CurrentCell = GrdBankPayment.CurrentRow.Cells[3];
                                }
                                else
                                {
                                    GrdBankPayment.CurrentRow.Cells[4].Selected = true;
                                    GrdBankPayment.CurrentCell = GrdBankPayment.CurrentRow.Cells[4];
                                }
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                            InnerCostDataDel(DtCostCenter);
                        }
                        for (int i = 0; i < GrdBankPayment.Rows.Count - 1; i++)
                        {
                            if (GrdBankPayment.Rows[i].Cells[3].Value == null)
                            {
                                GrdBankPayment.Rows[i].Cells[3].Value = "0.00";
                            }
                            if (GrdBankPayment.Rows[i].Cells[4].Value == null)
                            {
                                GrdBankPayment.Rows[i].Cells[4].Value = "0.00";
                            }
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value)))
                        {
                            AutoFillTDSValue(Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value));
                            AutoFillServiceValue(Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value));
                        }

                        
                        break;

                    case "Supplier":


                        break;

                    case "ServiceTax":
                        txtServicetaxCode.Text = FrmView.listvar;
                        txtServicetaxDescription.Text = FrmView.ListSubVar;
                        dt = BL.SelectBankPayments(txtServicetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "","");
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
                    case "ExciseTax":
                        txtExcisetaxCode.Text = FrmView.listvar;
                        txtExciseTaxName.Text = FrmView.ListSubVar;
                        dt = BL.SelectBankPayments(txtExcisetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "","");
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

                        dt = BL.SelectBankPayments(txtSaleTaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "","");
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
                        dt = BL.SelectBankPayments(TxtPaidByCode.Text, "Company", MdlAuto.StrAccYear, "", "", "", "","");
                        if (dt.Rows.Count > 0)
                        {

                            if (dt.Rows[0]["Company"].ToString() != "")
                            {
                                if (dt.Rows[0]["Company"].ToString() == "Company")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectBankPayments(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "", "","");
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
                                    dt1 = BL.SelectBankPayments(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "", "","");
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
                                    dt1 = BL.SelectBankPayments(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "", "","");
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

                    case "TDSAccount":
                        txtTdsAccCode.Text = FrmView.listvar;
                        txtTdsAccName.Text = FrmView.ListSubVar;
                        break;
                    case "SLocation":
                        txtLocCode.Text=FrmView.listvar;
                        TxtSLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "SAccountName":
                        TxtsAcccode.Text=FrmView.listvar;
                        txtsAccname.Text = FrmView.ListSubVar;
                        break;
                    case "SBillNo":
                        TxtSBillNo.Text = FrmView.listvar;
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
                    FlagG = "BP";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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
                DtData.Columns.Add(new DataColumn("ChequeNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Narration", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

                for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["VoucherNo"] = Convert.ToString(com);
                    DRow["ByTo"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[0].Value);
                    DRow["AccountCode"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value);
                    DRow["AccountName"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[2].Value);
                    DRow["Debit"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[3].Value);
                    DRow["Credit"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[4].Value);
                    DRow["ChequeNo"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[5].Value);
                    DRow["Narration"] = Convert.ToString(GrdBankPayment.Rows[i].Cells[8].Value);
                    DRow["LocationCode"] = TxtLocationCode.Text;
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                String AccPayee;
                String RndAmt, RndTax, ServiceValue, RndEd, RndServiceTax, RndTDS, InputEligibleST, InputEligibleTax, InputEligibleED, RndTDSWithout, FormReceivedDt,TdsAdvance;
                if (ChkRndAmt.Checked == true)
                {
                    RndAmt = "1";
                }
                else
                {
                    RndAmt = "0";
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
                if (Convert.ToString(ChkAccPayee.Checked) == "True")
                {
                    AccPayee = "1";
                }
                else
                {
                    AccPayee = "0";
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
                if (ChkServiceValue.Checked == true)
                {
                    ServiceValue = "1";
                }
                else
                {
                    ServiceValue = "0";
                }

                if (ChkTdsAdvance.Checked == true)
                {

                    TdsAdvance = "1";
                }
                else
                {
                    TdsAdvance = "0";
                }

                DtAllocateBills = DtDataBills;
                DtAllocateCostCentre = DtCostCenter;

                dt = BL.BankPayments(com.ToString(), TxtVocherDate.Text, TxtAccountYear.Text, TxtPaidByCode.Text, TxtPaidByName.Text, TxtTotalAmount.Text, TxtAmountWords.Text, TxtVocherNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName,
                 Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), DtAllocate, FlagType, txtCodeGen.Text, FlagG, txtPayeeName.Text, AccPayee, Cancel, TxtCancelReason.Text, CmbPaymentType.Text, TxtDDChequeNo.Text, TxtBillDate.Text, txtNarration.Text,
                 DtAllocateBills, TxtLocationCode.Text, TxtSubTotal.Text, txtServiceValue.Text, TxtAdvance.Text, cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text, txtRecipientValue.Text,
                 CmbSTType.Text, txtServicetaxCode.Text, txtServicetaxDescription.Text, txtSerTaxPer.Text, txtServiceTaxAmt.Text, txtSerCessPer.Text, txtSerCessAmount.Text, txtSerShCessPer.Text, txtSerShCessAmount.Text, RndServiceTax, InputEligibleST, txtLedgerCodeSertax.Text,
                 txtLedgerNameSertax.Text, txtLedgerCodeSerCess.Text, txtLedgerNameSerCess.Text, txtLedgerCodeSerShCess.Text, txtLedgerNameSerShCess.Text, txtExcisetaxCode.Text, txtExciseTaxName.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text,
                 TxtShCessAmt.Text, RndEd, InputEligibleED, TxtEDLedgerCode.Text, TxtEDLedgerName.Text, TxtEDLedgerCessCode.Text, TxtEDLedgerCessName.Text, TxtEDLedgerShCessCode.Text, TxtEDLedgerShCessName.Text, CmbSTType.Text, txtSaleTaxCode.Text, txtSaleTaxName.Text, TxtSTPer.Text,
                 TxtSTAmt.Text, CmbBillType.Text, TxtFormRecvDt.Text, RndTax, FormReceivedDt, InputEligibleTax, ServiceValue, TxtSalesLedgerCode.Text, TxtSalesLedgerName.Text,
                 TxtPackingForwardingPercent.Text, TxtPackingForwardingAmt.Text, TxtTotTax.Text, TxtOtherCharge.Text, TxtFreight.Text, TxtDiscountPer.Text, TxtDiscountAmt.Text, TxtGrandTot.Text, TxtNetTot.Text, RndAmt, TxtRndAmt.Text, cmbtds.Text, txtTdsTypeCode.Text,
                 txtTdsTypeName.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTdsValue.Text, txtTdsAccCode.Text, txtTdsAccName.Text, RndTDS, RndTDSWithout, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtServiceTaxAmt.Text, 
                 DtCostCenter, TxtTotalDebit.Text, TxtTotalCredit.Text,TxtChequeAmt.Text,TdsAdvance);

                DataTable Deletedt = BL.SelectBankPayments(com.ToString(), "Del1", "", "", "", "", TxtLocationCode.Text,"");

                int j = 0;
                string CreditAccount = "0";
                string DebitAccount = "0";
                string DebitAccountName = "";
                string CreditAccountName = "";
                if (ChkCancel.Checked == false)
                {
                    for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
                    {
                        string ByTo = GrdBankPayment.Rows[i].Cells[0].Value.ToString();
                        string AccCode = GrdBankPayment.Rows[i].Cells[1].Value.ToString();
                        string Debit = GrdBankPayment.Rows[i].Cells[3].Value.ToString();
                        string Credit = GrdBankPayment.Rows[i].Cells[4].Value.ToString();

                        for (j = 0; j <= GrdBankPayment.Rows.Count - 1; j++)
                        {
                            if (CreditAccount == "0")
                            {
                                if (GrdBankPayment.Rows[j].Cells[0].Value.ToString() == "TO")
                                {
                                    CreditAccount = GrdBankPayment.Rows[j].Cells[1].Value.ToString();
                                    CreditAccountName = GrdBankPayment.Rows[j].Cells[2].Value.ToString();
                                }
                            }
                        }
                        for (j = 0; j <= GrdBankPayment.RowCount - 1; j++)
                        {
                            if (DebitAccount == "0")
                            {
                                if (Convert.ToString(GrdBankPayment.Rows[j].Cells[0].Value) == "BY")
                                {
                                    DebitAccount = GrdBankPayment.Rows[j].Cells[1].Value.ToString();
                                    DebitAccountName = GrdBankPayment.Rows[j].Cells[2].Value.ToString();
                                }
                            }
                        }



                        string AccountCode = Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value);
                        Double DrEntry = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                        String salHead = "", Narration;
                        if (i == 0)
                        {
                            salHead = AccountCode;
                        }
                        Narration = txtNarration.Text;
                        DataTable dtTrans = new DataTable();

                        if (ByTo == "BY")
                        {
                            dtTrans = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "BP", "BY", TxtAccountYear.Text, "", TxtVocherDate.Text, "0", salHead, "", "", "Insert", "");

                        }
                        if (ByTo == "TO")
                        {
                            dtTrans = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "BP", "BY", TxtAccountYear.Text, "", TxtVocherDate.Text, "0", salHead, "", "", "Insert", "");

                        }

                    }
                }
                else
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "BP", "Delete");
                }




                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {

                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text);
                    string PaidByAccount = TxtPaidByCode.Text;

                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    Digit();
                    DtDataBills.Clear();
                    DtCostCenter.Clear();
                    LblMessage.Text = "";
                    GrdBankPayment.Rows.Clear();
                    ClearControl();
                    ChkAccPayee.Checked = true;
                    TdsEnable();
                    CmbPaymentType.SelectedIndex = 0;
                    TxtTotalDebit.Text = "0.00";
                    TxtTotalCredit.Text="0.00";
                    if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report2 = new FrmRptView("Reports//BankPayment.rpt", ("({Tbl_BankPaymentHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        Report2.Show();
                    }
                    if (MessageBox.Show("Do you want to Print Cheque?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        if (PaidByAccount == "A00534")
                        {
                            FrmRptView Report3 = new FrmRptView("Reports//HDFCBank.rpt", ("({Tbl_BankPaymentHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report3.Show();
                        }

                        else if (PaidByAccount == "A00208" || PaidByAccount == "A00209")
                        {
                            FrmRptView Report3 = new FrmRptView("Reports//ShinanBank.rpt", ("({Tbl_BankPaymentHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report3.Show();
                        }
                        else
                        {
                            FrmRptView Report1 = new FrmRptView("Reports//bankayCUBChq.rpt", ("({Tbl_BankPaymentHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report1.Show();
                        }
                    }
                  
                  // GrdSupplierPayment.Rows.Clear();
                    SW.SetFunctionalrights("Accounts", "Bank Payment");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP5.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtLocationCode.Focus();
                    TxtCancelReason.Enabled = false;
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
                GrdBankPayment.Rows.Clear();
                //string VocherNo = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[9].Value);
                dt = BL.SelectBankPayments(VocheNo, Type, "", "", "", "", TxtLocationCode.Text, "");
                if (dt.Rows.Count > 0)
                {
                    GrdBankPayment.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdBankPayment.Rows.Add();
                        GrdBankPayment.Rows[i].Cells[0].Value = dt.Rows[i]["ByTo"].ToString();
                        GrdBankPayment.Rows[i].Cells[1].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdBankPayment.Rows[i].Cells[2].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdBankPayment.Rows[i].Cells[3].Value = dt.Rows[i]["Debit"].ToString();
                        GrdBankPayment.Rows[i].Cells[4].Value = dt.Rows[i]["Credit"].ToString();
                        GrdBankPayment.Rows[i].Cells[5].Value = dt.Rows[i]["ChequeNo"].ToString();
                        GrdBankPayment.Rows[i].Cells[8].Value = dt.Rows[i]["Narration"].ToString();
                    }
                }
                SubTotal();
                CalculateBankAmount();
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
               // string VoucherNo = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[9].Value);
                dt = BL.SelectBankPayments(VocheNo, "SelectHd", "", "", "", "", TxtLocationCode.Text, "");
                if (dt.Rows.Count > 0)
                {
                    TxtVocherDate.Text = Convert.ToDateTime(dt.Rows[0]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtPaidByCode.Text = dt.Rows[0]["PaidByCode"].ToString();
                    TxtPaidByName.Text = dt.Rows[0]["PaidByName"].ToString();
                    //TxtBillDate.Text = Convert.ToDateTime(dt.Rows[0]["ChequeDate"].ToString()).ToString("dd/MM/yyyy");                   
                    txtNarration.Text = dt.Rows[0]["Narration"].ToString();
                    txtPayeeName.Text = dt.Rows[0]["PayeeName"].ToString();
                    CmbPaymentType.Text = dt.Rows[0]["PaymentType"].ToString();
                    TxtDDChequeNo.Text = dt.Rows[0]["DDChequeNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["ChequeDate"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = Convert.ToDateTime(dt.Rows[0]["ChequeDate"]).ToString("dd/MM/yyyy");
                    }
                    if (dt.Rows[0]["AccPayee"].ToString() == "1")
                    {
                        ChkAccPayee.Checked = true;
                    }
                    else
                    {
                        ChkAccPayee.Checked = false;
                    }
                    TxtTotalAmount.Text = dt.Rows[0]["TotalAmount"].ToString();
                    TxtAmountWords.Text = dt.Rows[0]["AmountInWords"].ToString();
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = dt.Rows[0]["CancelReason"].ToString();
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtSubTotal.Text = dt.Rows[0]["GoodsValue"].ToString();
                    txtServiceValue.Text = dt.Rows[0]["ServiceValue"].ToString();
                    TxtAdvance.Text = dt.Rows[0]["AdvanceValue"].ToString();
                    cmbSeriveType.Text = dt.Rows[0]["ServiceType"].ToString();
                    txtTaxableValuePer.Text = dt.Rows[0]["TaxableValuePer"].ToString();
                    txtTaxableValue.Text = dt.Rows[0]["TaxableValueAmount"].ToString();
                    txtProviderPer.Text = dt.Rows[0]["ProviderPer"].ToString();
                    txtProviderValue.Text = dt.Rows[0]["ProviderAmount"].ToString();
                    txtRecipientPer.Text = dt.Rows[0]["RecipientPer"].ToString();
                    txtRecipientValue.Text = dt.Rows[0]["RecipientAmount"].ToString();
                    CmbSTType.Text = dt.Rows[0]["ServiceTax"].ToString();
                    txtServicetaxCode.Text = dt.Rows[0]["STDescriptionCode"].ToString();
                    txtServicetaxDescription.Text = dt.Rows[0]["STDescriptionName"].ToString();
                    txtSerTaxPer.Text = dt.Rows[0]["ServiceTaxPer"].ToString();
                    txtServiceTaxAmt.Text = dt.Rows[0]["ServiceTaxAmount"].ToString();
                    txtSerCessPer.Text = dt.Rows[0]["STCessPer"].ToString();
                    txtSerCessAmount.Text = dt.Rows[0]["STCessAmount"].ToString();
                    txtSerShCessPer.Text = dt.Rows[0]["STSHCessPer"].ToString();
                    txtSerShCessAmount.Text = dt.Rows[0]["STSHCessAmount"].ToString();
                    if (dt.Rows[0]["ChkSTRountAmt"].ToString() == "1")
                    {
                        ChkRoundServiceTax.Checked = true;
                    }
                    else
                    {
                        ChkRoundServiceTax.Checked = false;
                    }
                    if (dt.Rows[0]["ChkSTInputEligible"].ToString() == "1")
                    {
                        ChkServiceEligible.Checked = true;
                    }
                    else
                    {
                        ChkServiceEligible.Checked = false;
                    }
                    txtLedgerCodeSertax.Text = dt.Rows[0]["SerTaxLedgerCode"].ToString();
                    txtLedgerNameSertax.Text = dt.Rows[0]["SerTaxLedgerName"].ToString();
                    txtLedgerCodeSerCess.Text = dt.Rows[0]["SerTaxCessLedgerCode"].ToString();
                    txtLedgerNameSerCess.Text = dt.Rows[0]["SerTaxCessLedgerName"].ToString();
                    txtLedgerCodeSerShCess.Text = dt.Rows[0]["SerTaxSHCessLedgerCode"].ToString();
                    txtLedgerNameSerShCess.Text = dt.Rows[0]["SerTaxSHCessLedgerName"].ToString();
                    txtExcisetaxCode.Text = dt.Rows[0]["EDDescriptionCode"].ToString();
                    txtExciseTaxName.Text = dt.Rows[0]["EDDescriptionName"].ToString();
                    txtEdPer.Text = dt.Rows[0]["EDTaxPer"].ToString();
                    txtEdAmount.Text = dt.Rows[0]["EDTaxAmount"].ToString();
                    TxtCessPer.Text = dt.Rows[0]["EDCessPer"].ToString();
                    TxtCessAmt.Text = dt.Rows[0]["EDCessAmount"].ToString();
                    TxtShCessPer.Text = dt.Rows[0]["EDSHCessPer"].ToString();
                    TxtShCessAmt.Text = dt.Rows[0]["EDSHCessAmt"].ToString();
                    if (dt.Rows[0]["ChkRoundED"].ToString() == "1")
                    {
                        ChkRndED.Checked = true;
                    }
                    else
                    {
                        ChkRndED.Checked = false;
                    }
                    if (dt.Rows[0]["ChkInputEligibleED"].ToString() == "1")
                    {
                        ChkEdEligible.Checked = true;
                    }
                    else
                    {
                        ChkEdEligible.Checked = false;
                    }
                    TxtEDLedgerCode.Text = dt.Rows[0]["EDLedgerCode"].ToString();
                    TxtEDLedgerName.Text = dt.Rows[0]["EDLedgerName"].ToString();
                    TxtEDLedgerCessCode.Text = dt.Rows[0]["EDCessLedgerCode"].ToString();
                    TxtEDLedgerCessName.Text = dt.Rows[0]["EDCessLedgerName"].ToString();
                    TxtEDLedgerShCessCode.Text = dt.Rows[0]["EDSHCessLedgerCode"].ToString();
                    TxtEDLedgerShCessName.Text = dt.Rows[0]["EDSHCessLedgerName"].ToString();
                    CmbSTType.Text = dt.Rows[0]["TaxType"].ToString();
                    txtSaleTaxCode.Text = dt.Rows[0]["TaxDescriptionCode"].ToString();
                    txtSaleTaxName.Text = dt.Rows[0]["TaxDescriptionName"].ToString();
                    TxtSTPer.Text = dt.Rows[0]["SalesTaxPer"].ToString();
                    TxtSTAmt.Text = dt.Rows[0]["SalesTaxAmount"].ToString();
                    CmbBillType.Text = dt.Rows[0]["BillType"].ToString();
                    if (Convert.ToString(dt.Rows[0]["FormReceivedDate"]) == "")
                    {
                        TxtFormRecvDt.Text = "";
                    }
                    else
                    {
                        TxtFormRecvDt.Text = Convert.ToDateTime(dt.Rows[0]["FormReceivedDate"]).ToString("dd/MM/yyyy");
                    }
                    if (dt.Rows[0]["ChkRoundTax"].ToString() == "1")
                    {
                        ChkRoundTax.Checked = true;
                    }
                    else
                    {
                        ChkRoundTax.Checked = false;
                    }
                    if (dt.Rows[0]["ChkFormReceived"].ToString() == "1")
                    {
                        ChkFormReceived.Checked = true;
                    }
                    else
                    {
                        ChkFormReceived.Checked = false;
                    }
                    if (dt.Rows[0]["ChkTaxInputEligible"].ToString() == "1")
                    {
                        chkSaleTaxEligible.Checked = true;
                    }
                    else
                    {
                        chkSaleTaxEligible.Checked = false;
                    }
                    if (dt.Rows[0]["ChkServicevalueBased"].ToString() == "1")
                    {
                        ChkServiceValue.Checked = true;
                    }
                    else
                    {
                        ChkServiceValue.Checked = false;
                    }
                    TxtSalesLedgerCode.Text = dt.Rows[0]["SalesLedgerCode"].ToString();
                    TxtSalesLedgerName.Text = dt.Rows[0]["SalesLedgerName"].ToString();
                    TxtPackingForwardingPercent.Text = dt.Rows[0]["PackingPer"].ToString();
                    TxtPackingForwardingAmt.Text = dt.Rows[0]["PackingAmount"].ToString();
                    TxtTotTax.Text = dt.Rows[0]["TaxTotal"].ToString();
                    TxtOtherCharge.Text = dt.Rows[0]["OtherCharges"].ToString();
                    TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                    TxtDiscountPer.Text = dt.Rows[0]["DiscountPer"].ToString();
                    TxtDiscountAmt.Text = dt.Rows[0]["DiscountAmount"].ToString();
                    TxtGrandTot.Text = dt.Rows[0]["GrandTotal"].ToString();
                    TxtNetTot.Text = dt.Rows[0]["NetTotal"].ToString();
                    if (dt.Rows[0]["ChkRound"].ToString() == "1")
                    {
                        ChkRndAmt.Checked = true;
                    }
                    else
                    {
                        ChkRndAmt.Checked = false;
                    }
                    TxtRndAmt.Text = dt.Rows[0]["RoundAmount"].ToString();
                    cmbtds.Text = dt.Rows[0]["TDS"].ToString();
                    txtTdsTypeCode.Text = dt.Rows[0]["TDSTypeCode"].ToString();
                    txtTdsTypeName.Text = dt.Rows[0]["TDSTypeName"].ToString();
                    TxtTDSPer.Text = dt.Rows[0]["TDSPer"].ToString();
                    TxtTDSAmt.Text = dt.Rows[0]["TDSAmount"].ToString();
                    txtTdsValue.Text = dt.Rows[0]["TDSValue"].ToString();
                    txtTdsAccCode.Text = dt.Rows[0]["TdsAccCode"].ToString();
                    txtTdsAccName.Text = dt.Rows[0]["TdsAccName"].ToString();
                    if (dt.Rows[0]["ChkRoundTDS"].ToString() == "1")
                    {
                        ChkTDSRnd.Checked = true;
                    }
                    else
                    {
                        ChkTDSRnd.Checked = false;
                    }
                    if (dt.Rows[0]["ChkTDSWithoutService"].ToString() == "1")
                    {
                        ChkTdsWithoutservice.Checked = true;
                    }
                    else
                    {
                        ChkTdsWithoutservice.Checked = false;
                    }
                    txtTds30kvalue.Text = dt.Rows[0]["Below30000PerAnnum"].ToString();
                    txtTdsAdvance.Text = dt.Rows[0]["TDSDeducted"].ToString();
                    txttransporter.Text = dt.Rows[0]["TransPorter"].ToString();
                    txtMaterial.Text = dt.Rows[0]["Material"].ToString();
                    txtOthers.Text = dt.Rows[0]["Others"].ToString();
                    txtServiceTaxAmt.Text = dt.Rows[0]["ServTax"].ToString();
                    TxtTotalDebit.Text = dt.Rows[0]["TotalDebit"].ToString();
                    TxtTotalCredit.Text = dt.Rows[0]["TotalCredit"].ToString();
                    if (dt.Rows[0]["TdsAdvance"].ToString() == "1")
                    {
                        ChkTdsAdvance.Checked = true;
                       
                    }
                    else
                    {
                        ChkTdsAdvance.Checked = false;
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

        private void FillGrid(string Load)
        {
            try
            {
                //GrdSBankPayment.Rows.Clear();
                DataTable dt1 = new DataTable();
                if (Load == "ShowAll")
                {
                    dt1 = BL.SelectBankPayments("", "FillGrid", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "","");
                }
                else if (Load == "Process")
                {
                    dt1 = BL.SelectBankPayments(TxtSVocherNo.Text, "Filter", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtsAcccode.Text, txtLocCode.Text,TxtSBillNo.Text);
                }
                else
                {
                    dt1 = BL.SelectBankPayments("", "FillGrid1", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "","");
                }
                if (dt1.Rows.Count > 0)
                {
                    GrdSBankPayment.AutoGenerateColumns = false;
                    GrdSBankPayment.DataSource = dt1;
                    SW.SWRowHeaderNo(GrdSBankPayment);
                }
                if (dt1.Rows.Count == 0)
                {
                    GrdSBankPayment.AutoGenerateColumns = false;
                    GrdSBankPayment.DataSource = dt1;
                    GrdSBankPayment.Refresh();
                }
                  /*  for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        GrdSBankPayment.Rows.Add();
                        GrdSBankPayment.Rows[i].Cells[0].Value = dt1.Rows[i]["VoucherNo"].ToString();
                        GrdSBankPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt1.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSBankPayment.Rows[i].Cells[2].Value = dt1.Rows[i]["PaidByCode"].ToString();
                        GrdSBankPayment.Rows[i].Cells[3].Value = dt1.Rows[i]["PaidByName"].ToString();
                        GrdSBankPayment.Rows[i].Cells[4].Value = dt1.Rows[i]["AccountCode"].ToString();
                        GrdSBankPayment.Rows[i].Cells[5].Value = dt1.Rows[i]["AccountName"].ToString();
                        GrdSBankPayment.Rows[i].Cells[9].Value = dt1.Rows[i]["LocationCode"].ToString();
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSBankPayment.Rows[i].Cells[9].Value.ToString());
                        GrdSBankPayment.Rows[i].Cells[6].Value = LocationName;
                    }*/
                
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
                Callsearch("BankPayment");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
            if (TxtSVocherNo.Text == "Press F1 For Help")
            {
                TxtSVocherNo.Text = "";
                TxtSVocherNo.ForeColor = Color.Black;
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
                        Callsearch("BankPayment");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BankPayment");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
            if (TxtSVocherNo.Text.Length == 0)
            {
                TxtSVocherNo.Text = "Press F1 For Help";
                TxtSVocherNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSVocherNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void GrdSBankPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSBankPayment.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Payment");
                        //FrmBankPayments_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP5.Enabled = false;
                        string Bank = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value);
                        TxtLocationCode.Text = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[9].Value);
                        TxtVocherNo.Text = Bank.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        txtCodeGen.Text = SW.SWGet_Name("Codegen", "Tbl_BankPaymentHt", "VoucherNo", Bank);

                        DisplayHeaderTable(Bank, "SelectHd");
                        DisplayDtTable(Bank, "SelectDt");
                        TxtSubTotal_Validated("", e);
                        DtDataBills = new DataTable();
                        DtDataBills = BL.SelectBankPayments(Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "SelectDtBill", "", TxtVocherDate.Text, "", "", TxtLocationCode.Text,"");

                        DtCostCenter = new DataTable();
                        DtCostCenter = BL.SelectBankPayments(Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "SelectPaymentCost", MdlAuto.StrAccYear, "", "", "", TxtLocationCode.Text,"");
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "BANK PAYMENT");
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
                        //      DisplayDtBill(Bank, "SelectDtBill");
                        //}

                        TbCtrlBankPayment.SelectedTab = Add;
                        TxtPaidByCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSBankPayment.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Payment");
                        //FrmBankPayments_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        {
                            if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                            {
                                if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                {
                                    if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                    {
                                        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                        {

                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                String LocationCode = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[9].Value);
                                                DeleteDtData = BL.SelectBankPayments(Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", LocationCode, "");
                                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSBankPayment.CurrentRow.Cells[0].Value), "BP", "Delete");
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
                                        }
                                    }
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

        private void GrdSBankPayment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSBankPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSBankPayment_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSBankPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlBankPayment_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlBankPayment.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        DTP5.Enabled = true;
                        SW.SWCntrlsClear(this);
                        GrdBankPayment.Rows.Clear();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        TdsEnable();
                    }
                    //BtnSubmit.Text = "&Submit";
                }
                if (TbCtrlBankPayment.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    GrdBankPayment.Rows.Clear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TdsEnable();
                    //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    //}
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    FillGrid("");
                    EnterLeave();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Payment");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdBankPayment.Rows.Clear();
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
               // TxtAmountWords.Text = SW.SWAmtToWord(TxtNetTot.Text);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                String Flg = "BP";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVocherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankPayment_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBankPayment, 1, 13);
                }

                if ((int)e.KeyCode == keyCode)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value)) && GrdBankPayment.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                // Bill Refference Details 

                if (GrdBankPayment.Rows[0].Cells[0].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.Rows[0].Cells[0].Value)))
                    {
                if (((Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY" && GrdBankPayment.CurrentCell.ColumnIndex == 3 && Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[3].Value) > 0)
                    || (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "TO" && GrdBankPayment.CurrentCell.ColumnIndex == 4 && 
                    Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[4].Value) > 0))
                    && Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "" && e.KeyCode == Keys.Enter)
                {
                    String dtbillref = SW.SWGet_NameTwo("billreference", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);

                    if (dtbillref == "YES")
                    {
                        if (GrdBankPayment.CurrentCell.ColumnIndex == 4)
                        {
                            Flag_D_C_BR = 1;
                        }
                        else
                        {
                            Flag_D_C_BR = 0;
                        }
                        GrpWoBills.Visible = false;
                        GrpBills.Visible = true;
                        grpCostCentre.Visible = false;
                        GrpBills.BringToFront();
                        GrpBills.Focus();
                        int intBillCount = 0;
                        if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
                        {
                            txtAmount.Text = GrdBankPayment.CurrentRow.Cells[3].Value.ToString();
                        }
                        else
                        {
                            txtAmount.Text = GrdBankPayment.CurrentRow.Cells[4].Value.ToString();
                        }
                        SohwLedgerValue(GrdBankPayment.CurrentRow.Cells[1].Value.ToString());
                        GrdSupplierPayment.Focus();
                        if (DtDataBills.Rows.Count > 0)
                        {
                            GrdSupplierPayment.Rows.Clear();

                            if (DtDataBills.Rows.Count > 0)
                            {
                                for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                {
                                    if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString()))// & (DtDataBills.Rows[i]["RowNo"].ToString() == GrdBankPayment.CurrentRow.Index.ToString()))
                                    {
                                        GrdSupplierPayment.Rows.Add();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[1].Value = DtDataBills.Rows[i]["InvoiceNo"].ToString();
                                        if (DtDataBills.Rows[intBillCount]["InvoiceDate"].ToString() != "" && DtDataBills.Rows[i]["InvoiceDate"].ToString() != null)
                                        {
                                            GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                        }
                                        else
                                        {
                                            GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = "";
                                        }
                                        GrdSupplierPayment.Rows[intBillCount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                        GrdSupplierPayment.Rows[intBillCount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[12].Value = DtDataBills.Rows[i]["BillType"].ToString();
                                        GrdSupplierPayment.Rows[intBillCount].Cells[13].Value = DtDataBills.Rows[i]["DueDays"].ToString();

                                        intBillCount = intBillCount + 1;
                                    }
                                }


                                CallSubTotal();
                                //if (GrdSupplierPayment.Rows.Count <= 1)
                                {
                                  //  GrdSupplierPayment.Rows.Clear();
                                    dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "Bills", TxtVocherDate.Text, "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), "", "");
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
                                            GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            BillType.Rows.Clear();
                                            BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), "", "");
                                            if (BillType.Rows.Count > 0)
                                            {
                                                GrdSupplierPayment.Rows[i].Cells[12].Value = BillType.Rows[0]["BillType"].ToString();
                                            }

                                            GrdSupplierPayment.Rows[i].Cells[13].Value = dt.Rows[i]["DueDays"].ToString();
                                        }
                                    }
                                }
                            }
                        }
                        else
                        {
                            GrdSupplierPayment.Rows.Clear();
                            dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "Bills", "", TxtVocherDate.Text, "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), "", "");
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
                                    BillType.Rows.Clear();
                                    BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), "", "");
                                    if (BillType.Rows.Count > 0)
                                    {
                                        GrdSupplierPayment.Rows[i].Cells[12].Value = BillType.Rows[0]["BillType"].ToString();
                                    }
                                    GrdSupplierPayment.Rows[i].Cells[13].Value = dt.Rows[i]["DueDays"].ToString();

                                }
                            }

                        }
                        CalculateDifference();
                    }
                }
            }
        }





                if (e.KeyCode == Keys.F2)
                {
                    int intCount = DtDataBills.Rows.Count;
                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                        CalculateDifference();
                    }
                    
                    SW.STRowDelete(GrdBankPayment);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBankPayment.Rows.Insert(GrdBankPayment.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdBankPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankPayment_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "TO")
            {
                if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "")
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = false;
                }
                else
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            else if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
            {
                if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "")
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = false;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
        }

        private void GrdBankPayment_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            CalculateBankAmount();
        }
        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdBankPayment.Rows[i].Cells[4].Value);
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();
            if (TxtNetTot.Text != "")
            {
                if (Convert.ToDouble(TxtNetTot.Text) == 0)
                {
                    TxtNetTot.Text = TotalCredit.ToString();
                }

                String Amtwords;
                //Amtwords = SW.SWAmtToWord(Convert.ToString(TxtNetTot.Text));
                //TxtAmountWords.Text = Amtwords.ToString();
            }
        }
        private void SubTotal()
        {
            try
            {
                Digit();
                Double _Amount, _GridAmount, _TotalAmt;
                _Amount = 0; _TotalAmt = 0;
                for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                    GrdBankPayment.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                    GrdBankPayment.Rows[i].Cells[3].Value = _GridAmount;
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                TxtTotalAmount.Text = (_TotalAmt.ToString());
                TxtSubTotal.Text = (_TotalAmt.ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankPayment_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value)) && GrdBankPayment.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                codegenew();
                if (Convert.ToDateTime(TxtVocherDate.Text) > DateTime.Now)
                {
                    TxtVocherDate.Text = "";
                    MessageBox.Show("Voucher Date Should not be greater than Current Date");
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
                //Amtwords = SW.SWAmtToWord(Convert.ToString(TxtNetTot.Text));
                //TxtAmountWords.Text = Amtwords.ToString();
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
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {

        }

        private void DTP5_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    string strmaxdate = "";
            //    strmaxdate = SW.SWGetMaxDate("Tbl_BankPaymentHt", "VoucherDate", "LocationCode", TxtLocationCode.Text, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"));
            //    if (strmaxdate != "")
            //    {
            //        if (Convert.ToDateTime(TxtVocherDate.Text) < Convert.ToDateTime(strmaxdate))
            //        {
            //            TxtVocherDate.Text = "";
            //            MessageBox.Show("Invalid Date");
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

        private void TxtVocherDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmBankPayments_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Bank Payments", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Bank Payments", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                    CheckNo = "0";
                    dt = BL.SelectBankPayments(TxtPaidByCode.Text, "Bankcode", "", "", "", "", TxtLocationCode.Text, "");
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
                    TxtDDChequeNo.Text = CheckNo;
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
                    TxtCancelReason.Tag = "S Cancel Reaason";
                    TxtCancelReason.Enabled = true;
                }
                else
                {
                    TxtCancelReason.Tag = "";
                    TxtCancelReason.Enabled = false;
                    TxtCancelReason.Clear();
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

        private void GrdBankPayment_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdBankPayment.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    LblBillDate.Visible = false;
                    TxtBillDate.Visible = false;
                    DTP1.Visible = false;
                    //TxtAccountCode.Tag = "S Account Code";

                }
                else if (CmbPaymentType.Text == "Cheque" || CmbPaymentType.Text == "DD" || CmbPaymentType.Text == "Inter Bank" || CmbPaymentType.Text == "NEFT" || CmbPaymentType.Text == "Direct Debit")
                {
                    LblDDChequeNo.Visible = true;
                    TxtDDChequeNo.Visible = true;

                    //  TxtDDChequeNo.Tag = "S DD Cheque No";
                    //TxtAccountCode.Tag = "";
                    LblNEFT.Visible = false;
                    TxtNEFTNo.Visible = false;
                    GrpCheque.Visible = true;
                    LblBillDate.Visible = true;
                    TxtBillDate.Tag = "D Cheque Date";
                    TxtBillDate.Visible = true;
                    DTP1.Visible = true;
                }

                if (CmbPaymentType.Text == "Cheque")
                {
                    if (StrAction == "Save")
                    {
                        CheckNo = "0";
                        dt = BL.SelectBankPayments(TxtPaidByCode.Text, "Bankcode", "", "", "", "", TxtLocationCode.Text, "");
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
                        TxtDDChequeNo.Text = CheckNo;
                        TxtBillDate.Text = TxtVocherDate.Text;
                    }
                }


                //else if (CmbPaymentType.Text == "NEFT")
                //{
                //    LblDDChequeNo.Visible = false;
                //    TxtDDChequeNo.Visible = false;
                //    TxtDDChequeNo.Tag = "";
                //  //  TxtAccountCode.Tag = "";

                //    LblNEFT.Visible = true;
                //    TxtNEFTNo.Visible = true;
                //    GrpCheque.Visible = true;
                //   // GrpAcc.Visible = false;
                //}
                else
                {
                    //GrpAcc.Visible = false;
                    GrpCheque.Visible = false;
                    LblBillDate.Visible = false;
                    TxtBillDate.Visible = false;
                    DTP1.Visible = false;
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
                //String LocationCode = Convert.ToString(GrdSBankPayment.CurrentRow.Cells[9].Value);
                dt = BL.SelectBankPayments(Voucherno, "SelectDtBill", "", "", "", "", TxtLocationCode.Text,"");
                if (dt.Rows.Count > 0)
                {
                    GrdSupplierPayment.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSupplierPayment.Rows.Add();
                        GrdSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["AgainstRef"].ToString();
                        GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                        if (dt.Rows[i]["BillDate"].ToString() != "" || dt.Rows[i]["BillDate"].ToString() != null)
                        {
                            GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdSupplierPayment.Rows[i].Cells[2].Value = "";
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



        }

        private void GrdSupplierPayment_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 5)
                {
                    //int SelectVal = 0;
                    //SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                    //if (SelectVal == 1)
                    //{
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                    //}
                    //else
                    //{
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    //}

                }
                //CallSubTotal();
                LblRowInsert.Visible = false;
                //SubTotalBillWise();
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
                    //int SelectVal = 0;
                    //SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value);
                    //if (SelectVal == 1)
                    //{
                    //    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value));

                    //    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                    //    {
                    //        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    //    }
                    //}


                    //if (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) > 0)
                    //{
                    //    if (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) > Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value))
                    //    {
                    //        MessageBox.Show("Paid Amount Should Not Be Greater Than Balance Amount", SW.strCompanyName);
                    //        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = "0.0";
                    //    }
                    //}

                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value));

                        if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                        {
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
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
                    if (Flag_D_C_BR == 1)
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Credit";
                    }
                    else
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Debit";
                    }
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
                    FrmV.ShowDialog(this);
                }
                //else
                //{
                //    MessageBox.Show("Location Already Selected ", SW.strCompanyName);
                //    //return;
                //}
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                //else
                //{
                //    MessageBox.Show("Location Already Selected ", SW.strCompanyName);
                //    //return;
                //}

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
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
                //else
                //{
                //    MessageBox.Show("Location Already Selected ", SW.strCompanyName);
                //    //return;
                //}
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

        private void GrdBankPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            #region Old Code

            //try
            //{
            //    if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[3].Value) > 0 && GrdBankPayment.CurrentCell.ColumnIndex == 7)
            //    {
            //        String CostCenterApplicable, Expense;
            //        CostCenterApplicable = SW.SWGet_Name("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value));
            //        if (CostCenterApplicable == "YES")
            //        {
            //            Expense = SW.SWGet_Name("MainGroup", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value));
            //            if (Expense == "DIRECT EXPENSES" || Expense == "INDIRECT EXPENSES")
            //            {
            //                GrpWoBills.Visible = false;
            //                GrpBills.Visible = false;
            //                grpCostCentre.Visible = true;
            //                grpCostCentre.BringToFront();
            //                txtCostCenterAmount.Text = GrdBankPayment.CurrentRow.Cells[3].Value.ToString();


            //                int intCount = DtCostCenter.Rows.Count;
            //                int intRow = 0;
            //                if (intCount > 0)
            //                {

            //                    GrdCostCentre.Rows.Clear();
            //                    for (int i = 0; i < intCount; i++)
            //                    {
            //                        if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GrdBankPayment.CurrentRow.Index.ToString()))
            //                        {
            //                            GrdCostCentre.Rows.Add();
            //                            GrdCostCentre.Rows[intRow].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
            //                            GrdCostCentre.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
            //                            GrdCostCentre.Rows[intRow].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
            //                            GrdCostCentre.Rows[intRow].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
            //                            GrdCostCentre.Rows[intRow].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
            //                            intRow++;
            //                        }
            //                        else
            //                        {
            //                            if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) && (DtCostCenter.Rows[i]["AccCode"].ToString() != GrdBankPayment.CurrentRow.Cells[1].Value.ToString()) && (DtCostCenter.Rows[i]["RowNo"].ToString() != GrdBankPayment.CurrentRow.Index.ToString()))
            //                            {
            //                                dt = BL.SelectBankPayments(TxtVocherNo.Text, "SelectCostCenter", "", "", "", "", TxtLocationCode.Text,"");
            //                                GrdCostCentre.Rows.Clear();
            //                                if (dt.Rows.Count > 0)
            //                                {
            //                                    for (int j = 0; j < dt.Rows.Count; j++)
            //                                    {
            //                                        GrdCostCentre.Rows.Add();
            //                                        GrdCostCentre.Rows[j].Cells[0].Value = dt.Rows[j]["LocationCode"].ToString();
            //                                        GrdCostCentre.Rows[j].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[j]["LocationCode"].ToString());
            //                                        GrdCostCentre.Rows[j].Cells[2].Value = dt.Rows[j]["CostCenterCode"].ToString();
            //                                        GrdCostCentre.Rows[j].Cells[3].Value = dt.Rows[j]["CostCenterName"].ToString();
            //                                        GrdCostCentre.Rows[j].Cells[4].Value = "0.00";

            //                                    }
            //                                }
            //                            }
            //                        }

            //                    }
            //                    double dblTotal = 0;
            //                    for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            //                    {
            //                        if (GrdCostCentre.Rows[i].Cells[4].Value != null)
            //                        {
            //                            dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));
            //                        }
            //                    }
            //                    txtCostTotal.Text = (dblTotal).ToString();
            //                }
            //                else
            //                {
            //                    GrdCostCentre.Rows.Clear();
            //                    dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "SelectPaymentCost", "", "", "", "", "","");
            //                    if (dt.Rows.Count > 0)
            //                    {
            //                        for (int i = 0; i < dt.Rows.Count; i++)
            //                        {
            //                            GrdCostCentre.Rows.Add();
            //                            GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
            //                            GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
            //                            GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
            //                            GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
            //                            GrdCostCentre.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();

            //                        }

            //                        //SubTotalBillWise();
            //                    }
            //                    else
            //                    {
            //                        DataTable dt1 = new DataTable();
            //                        dt1 = BL.SelectBankPayments(TxtVocherNo.Text, "SelectCostCenter", "", "", "", "", TxtLocationCode.Text,"");
            //                        GrdCostCentre.Rows.Clear();
            //                        if (dt1.Rows.Count > 0)
            //                        {
            //                            for (int i = 0; i < dt1.Rows.Count; i++)
            //                            {
            //                                GrdCostCentre.Rows.Add();
            //                                GrdCostCentre.Rows[i].Cells[0].Value = dt1.Rows[i]["LocationCode"].ToString();
            //                                GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt1.Rows[i]["LocationCode"].ToString());
            //                                GrdCostCentre.Rows[i].Cells[2].Value = dt1.Rows[i]["CostCenterCode"].ToString();
            //                                GrdCostCentre.Rows[i].Cells[3].Value = dt1.Rows[i]["CostCenterName"].ToString();
            //                                GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

            //                            }
            //                        }
            //                    }
            //                }
            //            }
            //        }
            //    }
            //    else if (GrdBankPayment.CurrentCell.ColumnIndex == 6)
            //    {
            //        if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[3].Value) > 0)
            //        {
            //            String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value));

            //            if (dtbillref == "YES")
            //            {
            //                GrpWoBills.Visible = false;
            //                GrpBills.Visible = true;
            //                grpCostCentre.Visible = false;
            //                GrpBills.BringToFront();
            //                GrpBills.Focus();
            //                int intBillCount = 0;
            //                txtAmount.Text = GrdBankPayment.CurrentRow.Cells[3].Value.ToString();
            //                if (DtDataBills.Rows.Count > 0)
            //                {
            //                    GrdSupplierPayment.Rows.Clear();

            //                    if (DtDataBills.Rows.Count > 0)
            //                    {
            //                        for (int i = 0; i < DtDataBills.Rows.Count; i++)
            //                        {
            //                            if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GrdBankPayment.CurrentRow.Index.ToString()))
            //                            {
            //                                GrdSupplierPayment.Rows.Add();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[1].Value = DtDataBills.Rows[i]["BillNo"].ToString();
            //                                if (DtDataBills.Rows[intBillCount]["BillDate"].ToString() != "" && DtDataBills.Rows[i]["BillDate"].ToString() != null)
            //                                {
            //                                    GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
            //                                }
            //                                else
            //                                {
            //                                    GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = "";
            //                                }
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[3].Value = DtDataBills.Rows[i]["BillAmount"].ToString();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[6].Value = DtDataBills.Rows[i]["AmountPaid"].ToString();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
            //                                GrdSupplierPayment.Rows[intBillCount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
            //                                intBillCount = intBillCount + 1;
            //                            }

            //                        }
            //                        CallSubTotal();
            //                        if (GrdSupplierPayment.Rows.Count <= 1)
            //                        {
            //                            GrdSupplierPayment.Rows.Clear();
            //                            dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "Bills", "", "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), "","");
            //                            if (dt.Rows.Count > 0)
            //                            {
            //                                for (int i = 0; i < dt.Rows.Count; i++)
            //                                {
            //                                    GrdSupplierPayment.Rows.Add();
            //                                    GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
            //                                    GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
            //                                    GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
            //                                    GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
            //                                    GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
            //                                    GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
            //                                    GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                                }

            //                            }
            //                            else
            //                            {
            //                                GrdSupplierPayment.Rows.Clear();
            //                                GrdSupplierPayment.Rows.Add();
            //                                GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
            //                                GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
            //                                GrdSupplierPayment.Rows[0].Cells[2].Value = "";
            //                                GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
            //                                GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
            //                                GrdSupplierPayment.Rows[0].Cells[6].Value = "0.00";
            //                                GrdSupplierPayment.Rows[0].Cells[7].Value = "0.00";
            //                                GrdSupplierPayment.Rows[0].Cells[8].Value = "0.00";
            //                                GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
            //                                GrdSupplierPayment.Rows[0].Cells[10].Value = "";
            //                            }
            //                        }


            //                    }
            //                }
            //                else
            //                {
            //                    GrdSupplierPayment.Rows.Clear();
            //                    dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "Bills", "", "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), "","");
            //                    if (dt.Rows.Count > 0)
            //                    {
            //                        for (int i = 0; i < dt.Rows.Count; i++)
            //                        {
            //                            GrdSupplierPayment.Rows.Add();
            //                            GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
            //                            GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
            //                            GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
            //                            GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
            //                            GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
            //                            GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
            //                            GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        }

            //                    }
            //                    else
            //                    {
            //                        GrdSupplierPayment.Rows.Clear();
            //                        GrdSupplierPayment.Rows.Add();
            //                        GrdSupplierPayment.Rows[0].Cells[0].Value = "New Ref.";
            //                        GrdSupplierPayment.Rows[0].Cells[1].Value = "Advance";
            //                        GrdSupplierPayment.Rows[0].Cells[2].Value = "";
            //                        GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
            //                        GrdSupplierPayment.Rows[0].Cells[4].Value = "0.00";
            //                        GrdSupplierPayment.Rows[0].Cells[6].Value = "0.00";
            //                        GrdSupplierPayment.Rows[0].Cells[7].Value = "0.00";
            //                        GrdSupplierPayment.Rows[0].Cells[8].Value = "0.00";
            //                        GrdSupplierPayment.Rows[0].Cells[9].Value = "Debit";
            //                        GrdSupplierPayment.Rows[0].Cells[10].Value = "";
            //                    }
            //                }
            //            }
            //        }
            //    }
            //    AccountTotalCal();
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
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text));//GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                if (SelectVal == 1)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                }

                CallSubTotal();
                CalculateDifference();
            }
        }

        private void GrdSupplierPayment_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void DefaultSelectTDS(int ColumnIndex)
        {
            if (ColumnIndex == 5)
            {
                if (GrdSupplierPayment.CurrentRow.Cells[5].Value != null)
                {
                    if (GrdSupplierPayment.CurrentRow.Cells[5].Value.ToString() == "True")
                    {
                        string voucherNo2 = Convert.ToString(GrdSupplierPayment.CurrentRow.Cells[10].Value);

                        for (int i = 0; i < GrdSupplierPayment.Rows.Count; i++)
                        {
                            if (GrdSupplierPayment.Rows[i].Cells[10].Value != null)
                            {

                                //////if (voucherNo2 == Convert.ToString(GrdSupplierPayment.Rows[i].Cells[10].Value) && Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value).Substring(0, 3).ToUpper() == "TDS")
                                //////{
                                //////    GrdSupplierPayment.Rows[i].Cells[5].Value = true;

                                //////    GrdSupplierPayment.Rows[i].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text));//GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                                //////    GrdSupplierPayment.Rows[i].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                                //////}
                            }
                        }
                    }
                }
            }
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

                DefaultSelectTDS(e.ColumnIndex);
                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                }
            }

            if (GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value != null)
            {
                CallSubTotal();
                CalculateDifference();
            }

            if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value)))
            {
                if (Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                {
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[1].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[2].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[3].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[7].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = false;
                }
            }
        }

        private void CalculateDifference()
        {
            try
            {
                double dblTotal = 0;
                double CrTotal = 0;
                double NewReffTotal = 0;
                double NewReffCrTotal = 0;

                if (TxtTotCredit.Text == "") TxtTotCredit.Text = "0";
                if (TxtDebit.Text == "") TxtDebit.Text = "0";
                if (TxtDiffCrDr.Text == "") TxtDiffCrDr.Text = "0";
                if (txtLedgerValue.Text == "") txtLedgerValue.Text = "0";

                if (GrdSupplierPayment.Rows.Count > 1)
                {
                    for (int i = 0; i < GrdSupplierPayment.Rows.Count - 1; i++)
                    {
                        if (Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value) == "Credit" && Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value) == "Against Ref.")
                        {
                            CrTotal = CrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                        }

                        else if (Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value) == "Debit" && Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value) == "Against Ref.")
                        {
                            dblTotal = dblTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                        }
                        else if (Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value) == "Debit" && Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value) == "New Ref.")
                        {
                            NewReffTotal = NewReffTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                        }
                        else if (Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value) == "Credit" && Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value) == "New Ref.")
                        {
                            NewReffCrTotal = NewReffCrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                        }
                    }
                }

                TxtTotCredit.Text = Math.Round((CrTotal + NewReffCrTotal), 2).ToString();
                TxtDebit.Text = Math.Round((dblTotal + NewReffTotal),2).ToString();
                TxtDiffCrDr.Text = Math.Round((Convert.ToDouble(TxtDebit.Text) - Convert.ToDouble(TxtTotCredit.Text)),2).ToString();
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

        private void CallSubTotal()
        {
            try
            {
                double dblTotal = 0;
                double CrTotal = 0;
                double NewReffTotal = 0;
                double NewReffCrTotal = 0;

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

                            #region OldCode
                            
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
                            else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Credit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                            {
                                NewReffCrTotal = NewReffCrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                            }
                        }
                    }
                }

                TxtTotCredit.Text = Math.Round((CrTotal + NewReffCrTotal), 2).ToString();
                TxtTotalDebit.Text = Math.Round((dblTotal + NewReffTotal),2).ToString();

                #region old Code

                //if (dblTotal >= CrTotal)
                //{
                //    TxtTotalAmount1.Text = (dblTotal - CrTotal).ToString();
                //}
                //else
                //{
                //    TxtTotalAmount1.Text = (CrTotal - dblTotal).ToString();
                //}
                // TxtTotalAmount1.Text = (CrTotal - dblTotal) .ToString();

                #endregion
                if (Flag_D_C_BR == 1)
                {
                    TxtTotalAmount1.Text = Math.Round(((dblTotal - CrTotal) + NewReffCrTotal), 2).ToString();
                }
                else
                {
                    TxtTotalAmount1.Text = Math.Round(((CrTotal - dblTotal) + NewReffTotal), 2).ToString();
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
        private void btnOk_Click_1(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.Rows[CurrentRow].Cells[1].Value)))
            {
                MessageBox.Show("Check Main Grid Account Code", SW.strCompanyName);
                return;
            }

            //txtAmount.Text = TxtTotalAmount1.Text;
            if (Convert.ToDouble(txtAmount.Text) == Convert.ToDouble(TxtTotalAmount1.Text))
            {
                InnerDataDel(DtDataBills);

                for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) > 0)
                    {
                        DRowBill = DtDataBills.NewRow();
                        DRowBill["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text;
                        DRowBill["AccCode"] = GrdBankPayment.Rows[CurrentRow].Cells[1].Value.ToString();
                        DRowBill["AgainstRef"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value);
                        DRowBill["InvoiceNo"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value);
                        DRowBill["InvoiceDate"] = Convert.ToString(Convert.ToDateTime(GrdSupplierPayment.Rows[i].Cells[2].Value).ToString("dd/MM/yyyy"));
                        DRowBill["InvoiceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[3].Value);
                        DRowBill["BalanceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[4].Value);
                        DRowBill["CheckSelect"] = Convert.ToInt16(GrdSupplierPayment.Rows[i].Cells[5].Value);
                        DRowBill["AmountReceived"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[6].Value);
                        DRowBill["Balance"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[8].Value);
                        DRowBill["CrDr"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value);
                        DRowBill["VoucherNo2"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[10].Value);
                        //DRowBill["BillType"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[12].Value);
                        DRowBill["BillType"] = SW.SWGet_Name("voucher", "Tbl_VoucherType", "voucherName",Convert.ToString(GrdSupplierPayment.Rows[i].Cells[12].Value));

                        DRowBill["DueDays"] = Convert.ToInt32(GrdSupplierPayment.Rows[i].Cells[13].Value);
                        DRowBill["RowNo"] = GrdBankPayment.Rows[CurrentRow].Index.ToString();
                        DRowBill["SlNo"] = Convert.ToInt32(i + 1);
                        DtDataBills.Rows.Add(DRowBill);
                        DtAllocateBills = DtDataBills;
                    }
                }


                

                GrpWoBills.Visible = true;
                GrpBills.Visible = false;
                grpCostCentre.Visible = false;
                GrpWoBills.BringToFront();
                if (Convert.ToString(GrdBankPayment.Rows[CurrentRow].Cells[0].Value) == "BY")
                {
                    GrdBankPayment.Rows[CurrentRow].Cells[3].Value = txtAmount.Text;
                }
                else
                {
                    GrdBankPayment.Rows[CurrentRow].Cells[4].Value = txtAmount.Text;
                }
                GrdBankPayment.Rows[CurrentRow].Cells[4].Selected = true;
                GrdBankPayment.CurrentCell = GrdBankPayment.Rows[CurrentRow].Cells[4];

                SW.SWGridLastColRowGen(GrdBankPayment, 0, 13);
                CurrentRow = GrdBankPayment.CurrentRow.Index;
                GrdBankPayment.Focus();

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
            double Amount = 0;

            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[4].Value != null)
                {
                    Amount = Amount + Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value);
                }
            }

            if (Convert.ToDouble(txtCostCenterAmount.Text) == Convert.ToDouble(txtCostTotal.Text))
            {
                InnerCostDataDel(DtCostCenter);
                int intCount = GrdCostCentre.Rows.Count;
                DataRow drRow;
                for (int i = 0; i < intCount - 1; i++)
                {
                    if (GrdCostCentre.Rows[i].Cells[0].Value.ToString() != "")
                    {
                        drRow = DtCostCenter.NewRow();
                        drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text;
                        drRow["AccCode"] = GrdBankPayment.Rows[CurrentRow].Cells[1].Value.ToString();
                        drRow["LocationCode"] = GrdCostCentre.Rows[i].Cells[0].Value.ToString();
                        drRow["CostCenterCode"] = GrdCostCentre.Rows[i].Cells[2].Value.ToString();
                        drRow["CostCenterName"] = GrdCostCentre.Rows[i].Cells[3].Value.ToString();
                        drRow["Amount"] = GrdCostCentre.Rows[i].Cells[4].Value.ToString();
                        drRow["RowNo"] = GrdBankPayment.Rows[CurrentRow].Index.ToString();
                        drRow["SlNo"] = i + 1;

                        DtCostCenter.Rows.Add(drRow);
                        DtAllocateCostCentre = DtCostCenter;
                    }
                }
                DtAllocateCostCentre = DtCostCenter;
                GrpWoBills.Visible = true;
                GrpBills.Visible = false;
                grpCostCentre.Visible = false;
                GrpWoBills.BringToFront();
                CurrentRow = GrdBankPayment.CurrentRow.Index;
            }
            else
            {
                MessageBox.Show("Cost Center Amount Mismatch");
                return;
            }

        }


        private void GrdCostCentre_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Digit();
            double dblTotal = 0;

            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[4].Value != null)
                {
                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));
                }
            }
            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void GrdCostCentre_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0;

            Digit();
            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[4].Value != null)
                {
                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));
                }
            }
            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void GrdCostCentre_Validated(object sender, EventArgs e)
        {
            double dblTotal = 0;
            Digit();
            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[4].Value != null)
                {
                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));
                }
            }

            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void GrdCostCentre_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCentre);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCentre_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCentre);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string AccCode = Convert.ToString(GrdBankPayment.Rows[CurrentRow].Cells[1].Value);

                        if ((DtDataBills.Rows[j - 1]["VoucherNo"].ToString() == VoucherNo && DtDataBills.Rows[j - 1]["AccCode"].ToString() == AccCode))
                        {
                            DtDataBills.Rows.Remove(DtDataBills.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerCostDataDel(DataTable DT2)
        {
            try
            {
                string VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string AccCode = Convert.ToString(GrdBankPayment.Rows[CurrentRow].Cells[1].Value);

                        if ((DtCostCenter.Rows[j - 1]["VoucherNo"].ToString() == VoucherNo && DtCostCenter.Rows[j - 1]["AccCode"].ToString() == AccCode))
                        {
                            DtCostCenter.Rows.Remove(DtCostCenter.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankPayment_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdBankPayment.Columns[e.ColumnIndex].Selected = false;
                            GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                            {
                                Double TotalDebit = 0.00, TotalCredit = 0.00;
                                for (int i = 1; i < GrdBankPayment.RowCount - 1; i++)
                                {
                                    TotalDebit = TotalDebit + Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                                    TotalCredit = TotalCredit + Convert.ToDouble(GrdBankPayment.Rows[i].Cells[4].Value);
                                }
                                if (Convert.ToDouble(GrdBankPayment.Rows[0].Cells[3].Value.ToString()) == 0)
                                {
                                    GrdBankPayment.Rows[0].Cells[3].Value = ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtAdvance.Text)) - TotalDebit).ToString();
                                }
                                GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                if (e.RowIndex == 1)
                                {
                                    if (ChkEdEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtEdPer.Text) > 0 && Convert.ToDouble(txtEdAmount.Text) > 0)
                                        {
                                            GrdBankPayment.Rows[e.RowIndex].Cells[1].Value = txtLedgeCodeExcise.Text;
                                            GrdBankPayment.Rows[e.RowIndex].Cells[2].Value = txtLedgeNameExcise.Text;
                                            GrdBankPayment.Rows[e.RowIndex].Cells[3].Value = txtEdAmount.Text;
                                            GrdBankPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdBankPayment.Rows.Add();
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[1].Value = txtLedgeCodeCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[2].Value = txtLedgeNameCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[3].Value = TxtCessAmt.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdBankPayment.Rows.Add();
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[1].Value = txtLedgeCodeShCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[2].Value = txtLedgeNameShCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[3].Value = TxtShCessAmt.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                        }
                                    }
                                    if (ChkServiceEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtSerTaxPer.Text) > 0 && Convert.ToDouble(txtSerTaxAmount.Text) > 0)
                                        {
                                            GrdBankPayment.Rows[e.RowIndex].Cells[1].Value = txtLedgerCodeSertax.Text;
                                            GrdBankPayment.Rows[e.RowIndex].Cells[2].Value = txtLedgerNameSertax.Text;
                                            GrdBankPayment.Rows[e.RowIndex].Cells[3].Value = txtSerTaxAmount.Text;
                                            GrdBankPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdBankPayment.Rows.Add();
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[1].Value = txtLedgerCodeSerCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[2].Value = txtLedgerNameSerCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[3].Value = txtSerCessAmount.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdBankPayment.Rows.Add();
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[1].Value = txtLedgerCodeSerShCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[2].Value = txtLedgerNameSerShCess.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[3].Value = txtSerShCessAmount.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                        }
                                    }
                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                        {
                                            GrdBankPayment.Rows.Add();
                                            GrdBankPayment.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdBankPayment.Rows[e.RowIndex + 3].Cells[1].Value = txtLedgeCodeSaleTax.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 3].Cells[2].Value = txtLedgeNameSaleTax.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 3].Cells[3].Value = TxtSTAmt.Text;
                                            GrdBankPayment.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";

                                        }
                                    }

                                    if (Convert.ToDouble(TxtFreight.Text)>0) 
                                    {
                                        GrdBankPayment.Rows.Add();
                                        GrdBankPayment.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                        GrdBankPayment.Rows[e.RowIndex + 3].Cells[1].Value = "A00410";
                                        GrdBankPayment.Rows[e.RowIndex + 3].Cells[2].Value = "FREIGHT - PURCHASE";
                                        GrdBankPayment.Rows[e.RowIndex + 3].Cells[3].Value = TxtFreight.Text;
                                        GrdBankPayment.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";
                                    }
                                    


                                }
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {


                                GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                GrdBankPayment.Rows[e.RowIndex].Cells[1].Value = TxtPaidByCode.Text;
                                GrdBankPayment.Rows[e.RowIndex].Cells[2].Value = TxtPaidByName.Text;
                                GrdBankPayment.Rows[e.RowIndex].Cells[4].Value =Convert.ToDouble(TxtTotalDebit.Text) -Convert.ToDouble(TxtTotalCredit.Text);
                                GrdBankPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";

                                if (Convert.ToDouble(TxtTDSAmt.Text) > 0)
                                {
                                   // GrdBankPayment.Rows.Add();
                                   // GrdBankPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                   //// GrdBankPayment.Rows[e.RowIndex + 1].Cells[1].Value = TxtPaidByCode.Text;
                                   //// GrdBankPayment.Rows[e.RowIndex + 1].Cells[2].Value = TxtPaidByName.Text;
                                   // GrdBankPayment.Rows[e.RowIndex + 1].Cells[1].Value = Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value);
                                   // GrdBankPayment.Rows[e.RowIndex + 1].Cells[2].Value = Convert.ToString(GrdBankPayment.Rows[0].Cells[2].Value);
                                   // GrdBankPayment.Rows[e.RowIndex + 1].Cells[3].Value = TxtTDSAmt.Text;
                                   // GrdBankPayment.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                    GrdBankPayment.Rows.Add();
                                    GrdBankPayment.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "TO";
                                    GrdBankPayment.Rows[e.RowIndex + 1].Cells[1].Value = txtTdsAccCode.Text;
                                    GrdBankPayment.Rows[e.RowIndex + 1].Cells[2].Value = txtTdsAccName.Text;
                                    GrdBankPayment.Rows[e.RowIndex + 1].Cells[4].Value = TxtTDSAmt.Text;
                                    GrdBankPayment.Rows[e.RowIndex + 1].Cells[3].Value = "0.00";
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
                                Double TotalDebit = 0.00, TotalCredit = 0.00;
                                for (int i = 0; i < GrdBankPayment.RowCount - 2; i++)
                                {
                                    TotalDebit = TotalDebit + Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
                                    TotalCredit = TotalCredit + Convert.ToDouble(GrdBankPayment.Rows[i].Cells[4].Value);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            }
                        }
                    }
                    else if (e.ColumnIndex == 3 || e.ColumnIndex == 4) //&& GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {

                        String CostCenterApplicable, Expense;
                        CostCenterApplicable = SW.SWGet_NameTwo("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                        if (CostCenterApplicable == "YES")
                        {
                            Expense = SW.SWGet_NameTwo("MainGroup", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                            if (Expense == "DIRECT EXPENSES" || Expense == "INDIRECT EXPENSES")
                            {
                                GrpWoBills.Visible = false;
                                GrpBills.Visible = false;
                                grpCostCentre.Visible = true;
                                grpCostCentre.BringToFront();

                                if (GrdBankPayment.CurrentRow.Cells[0].Value.ToString() == "TO")
                                {
                                    txtCostCenterAmount.Text = GrdBankPayment.CurrentRow.Cells[4].Value.ToString();
                                }
                                else
                                {
                                    txtCostCenterAmount.Text = GrdBankPayment.CurrentRow.Cells[3].Value.ToString();
                                }


                                int intCount = DtCostCenter.Rows.Count;
                                int intRow = 0;
                                if (intCount > 0)
                                {

                                    GrdCostCentre.Rows.Clear();
                                    for (int i = 0; i < intCount; i++)
                                    {
                                        if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString()))
                                        {
                                            GrdCostCentre.Rows.Add();
                                            GrdCostCentre.Rows[intRow].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                                            GrdCostCentre.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                                            GrdCostCentre.Rows[intRow].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                                            GrdCostCentre.Rows[intRow].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCentre.Rows[intRow].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                                            intRow++;
                                        }
                                    }

                                    if (GrdCostCentre.Rows.Count <= 1)
                                    {
                                        //if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) && (DtCostCenter.Rows[i]["AccCode"].ToString() != GrdBankPayment.CurrentRow.Cells[1].Value.ToString()) && (DtCostCenter.Rows[i]["RowNo"].ToString() != GrdBankPayment.CurrentRow.Index.ToString()))
                                        {
                                            dt = BL.SelectBankPayments(TxtVocherNo.Text, "SelectCostCenter", MdlAuto.StrAccYear, "", "", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), TxtLocationCode.Text, "");
                                            GrdCostCentre.Rows.Clear();
                                            if (dt.Rows.Count > 0)
                                            {
                                                for (int j = 0; j < dt.Rows.Count; j++)
                                                {
                                                    GrdCostCentre.Rows.Add();
                                                    GrdCostCentre.Rows[j].Cells[0].Value = dt.Rows[j]["LocationCode"].ToString();
                                                    GrdCostCentre.Rows[j].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[j]["LocationCode"].ToString());
                                                    GrdCostCentre.Rows[j].Cells[2].Value = dt.Rows[j]["CostCenterCode"].ToString();
                                                    GrdCostCentre.Rows[j].Cells[3].Value = dt.Rows[j]["CostCenterName"].ToString();
                                                    GrdCostCentre.Rows[j].Cells[4].Value = "0.00";

                                                }
                                            }
                                        }
                                    }
                                    double dblTotal = 0;
                                    for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
                                    {
                                        if (GrdCostCentre.Rows[i].Cells[4].Value != null)
                                        {
                                            dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));
                                        }
                                    }
                                    txtCostTotal.Text = (dblTotal).ToString();
                                }
                                else
                                {
                                    GrdCostCentre.Rows.Clear();
                                    dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "SelectPaymentCost", MdlAuto.StrAccYear, "", "", "", "", "");
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdCostCentre.Rows.Add();
                                            GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                            GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                                            GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                            GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCentre.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();

                                        }

                                        //SubTotalBillWise();
                                    }
                                    else
                                    {
                                        DataTable dt1 = new DataTable();
                                        dt1 = BL.SelectBankPayments(TxtVocherNo.Text, "SelectCostCenter", MdlAuto.StrAccYear, "", "", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), TxtLocationCode.Text, "");
                                        GrdCostCentre.Rows.Clear();
                                        if (dt1.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < dt1.Rows.Count; i++)
                                            {
                                                GrdCostCentre.Rows.Add();
                                                GrdCostCentre.Rows[i].Cells[0].Value = dt1.Rows[i]["LocationCode"].ToString();
                                                GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt1.Rows[i]["LocationCode"].ToString());
                                                GrdCostCentre.Rows[i].Cells[2].Value = dt1.Rows[i]["CostCenterCode"].ToString();
                                                GrdCostCentre.Rows[i].Cells[3].Value = dt1.Rows[i]["CostCenterName"].ToString();
                                                GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                            }
                                        }
                                    }
                                }
                            }
                        }

                        else
                        {



                            if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != ""  && (Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[3].Value) >= 0 || (Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[4].Value) > 0)))
                            {
                                String dtbillref = SW.SWGet_NameTwo("billreference", "tbl_account", "AccCode", Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);

                                if (dtbillref == "YES")
                                {
                                    if (e.ColumnIndex == 4)
                                    {
                                        Flag_D_C_BR = 1;
                                    }
                                    else
                                    {
                                        Flag_D_C_BR = 0;
                                    }
                                    GrpWoBills.Visible = false;
                                    GrpBills.Visible = true;
                                    grpCostCentre.Visible = false;
                                    GrpBills.BringToFront();
                                    GrdSupplierPayment.Focus();
                                    int intBillCount = 0;
                                    if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
                                    {
                                        txtAmount.Text = GrdBankPayment.CurrentRow.Cells[3].Value.ToString();
                                    }
                                    else
                                    {
                                        txtAmount.Text = GrdBankPayment.CurrentRow.Cells[4].Value.ToString();
                                    }
                                    
                                    SohwLedgerValue(GrdBankPayment.CurrentRow.Cells[1].Value.ToString());
                                    GrdSupplierPayment.Focus();

                                    if (DtDataBills.Rows.Count > 0)
                                    {
                                        GrdSupplierPayment.Rows.Clear();

                                        if (DtDataBills.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                            {
                                                if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GrdBankPayment.CurrentRow.Cells[1].Value.ToString())) //& (DtDataBills.Rows[i]["RowNo"].ToString() == GrdBankPayment.CurrentRow.Index.ToString()))
                                                {
                                                    GrdSupplierPayment.Rows.Add();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[1].Value = DtDataBills.Rows[i]["InvoiceNo"].ToString();
                                                    if (DtDataBills.Rows[intBillCount]["InvoiceDate"].ToString() != "" && DtDataBills.Rows[i]["InvoiceDate"].ToString() != null)
                                                    {
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                                    }
                                                    else
                                                    {
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = "";
                                                    }
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                                    GrdSupplierPayment.Rows[intBillCount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                                    //GrdSupplierPayment.Rows[intBillCount].Cells[12].Value = DtDataBills.Rows[i]["BillType"].ToString();
                                                    string Bill = DtDataBills.Rows[i]["BillType"].ToString();

                                                    GrdSupplierPayment.Rows[intBillCount].Cells[12].Value = SW.SWGet_Name("voucherName", "Tbl_VoucherType", "voucher", Bill);

                                                    GrdSupplierPayment.Rows[intBillCount].Cells[13].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                                    //GrdSupplierPayment.Rows[intBillCount].Cells[11].Value = DtDataBills.Rows[i]["DueDate"].ToString();

                                                    intBillCount = intBillCount + 1;
                                                }

                                            }
                                            CallSubTotal();
                                            //if (GrdSupplierPayment.Rows.Count <= 1)
                                            {
                                                //GrdSupplierPayment.Rows.Clear();
                                                dt.Rows.Clear();
                                                dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim(), "PendingBills", MdlAuto.StrAccYear, GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), TxtVocherDate.Text, DtDataBills);
                                                if (dt.Rows.Count > 0)
                                                {
                                                    for (int i = 0; i < dt.Rows.Count; i++)
                                                    {
                                                        GrdSupplierPayment.Rows.Add();
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[0].Value = "Against Ref.";
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                                        //GrdSupplierPayment.Rows[intBillCount].Cells[11].Value = dt.Rows[i]["VoucherNo"].ToString();

                                                        BillType.Rows.Clear();
                                                        BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text, "");
                                                        if (BillType.Rows.Count > 0)
                                                        {
                                                            string Bill = BillType.Rows[0]["BillType"].ToString();
                                                            GrdSupplierPayment.Rows[intBillCount].Cells[12].Value = SW.SWGet_Name("voucherName", "Tbl_VoucherType", "voucher", Bill);
                                                            //GrdSupplierPayment.Rows[intBillCount].Cells[12].Value = BillType.Rows[0]["BillType"].ToString();
                                                        }
                                                        GrdSupplierPayment.Rows[intBillCount].Cells[13].Value = dt.Rows[i]["DueDays"].ToString();
                                                        intBillCount = intBillCount + 1;
                                                    }

                                                }
                                            }


                                        }
                                    }
                                    else
                                    {
                                        GrdSupplierPayment.Rows.Clear();
                                        dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "Bills", MdlAuto.StrAccYear, TxtVocherDate.Text, "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text, "");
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
                                                BillType.Rows.Clear();
                                                BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text, "");
                                                if (BillType.Rows.Count > 0)
                                                {
                                                    string Bill = BillType.Rows[0]["BillType"].ToString();
                                                    GrdSupplierPayment.Rows[i].Cells[12].Value = SW.SWGet_Name("voucherName", "Tbl_VoucherType", "voucher", Bill);
                                                    //GrdSupplierPayment.Rows[i].Cells[12].Value = BillType.Rows[0]["BillType"].ToString();
                                                }
                                                GrdSupplierPayment.Rows[i].Cells[13].Value = dt.Rows[i]["DueDays"].ToString();
                                            }
                                        }
                                    }

                                    CalculateDifference();
                                }
                            }
                        }


                        // Inner Grid End
                    }
                }

                int count = 0;
                CurrentRow = GrdBankPayment.CurrentRow.Index;
                //int count1 = 0;
                count = GrdBankPayment.Rows.Count;
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankPayment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankPayment);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankPayment_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankPayment);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cmbSeriveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                dt = BL.SelectBankPayments(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "");
                if (cmbSeriveType.Text == "")
                {
                    txtTaxableValuePer.Clear();
                    txtProviderPer.Clear();
                    txtRecipientPer.Clear();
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
        }

        private void txtSerShCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtSerShCessPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtSerShCessPer.Text)))
                    {
                        txtSerShCessPer.Text = "";

                        txtSerShCessPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtSerShCessPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSerCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtSerCessPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtSerCessPer.Text)))
                    {
                        txtSerCessPer.Text = "";

                        txtSerCessPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtSerCessPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalculateNetTotal()
        {

            try
            {
                Double NetAmt = 0.00, TotTax;
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (StrAction != "View")
                {
                    Digit();

                    if (cmbSeriveType.Text != "")
                    {
                        dt = BL.SelectBankPayments(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", TxtLocationCode.Text, "");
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



                    if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                    {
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

                        if (txtSerTaxPer.Text != "0.00")
                        {
                            float SerTaxper = float.Parse(txtSerTaxPer.Text);
                            Double SerTaxAmt = 0;
                            if (txtServiceTaxApplicable.Text == "YES")
                            {
                                SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtProviderValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            }
                            else
                            {
                                SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtServiceValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            }
                            txtSerTaxAmount.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                        }
                        if (txtSerCessPer.Text != "0.00")
                        {
                            float SerCessper = float.Parse(txtSerCessPer.Text);
                            Double SerCessAmt = SerCessper * ((Convert.ToDouble(txtSerTaxAmount.Text)) / 100);
                            txtSerCessAmount.Text = STCOM.STRndFormatNo(SerCessAmt, 0).ToString();
                        }

                        if (txtSerShCessPer.Text != "0.00")
                        {
                            float SerSHper = float.Parse(txtSerShCessPer.Text);
                            Double SerShAmt = SerSHper * ((Convert.ToDouble(txtSerTaxAmount.Text)) / 100);
                            txtSerShCessAmount.Text = STCOM.STRndFormatNo(SerShAmt, 0).ToString();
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
                            txttransporter.Text = TxtNetTot.Text;
                        }
                        else
                        {
                            txttransporter.Text = "0.00";
                        }
                        if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                        {
                            txtMaterial.Text = (((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text))).ToString();
                        }
                        else
                        {
                            txtMaterial.Text = "0.00";
                        }
                        if (Convert.ToDouble(TxtAdvance.Text) > 0)
                        {
                            txtOthers.Text = Convert.ToDouble(TxtAdvance.Text).ToString();
                        }
                        if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                        {
                            cmbtds.Text = "NO";
                        }
                        if (Convert.ToDouble(txtServiceValue.Text) > 0)
                        {
                            cmbtds.Text = "YES";
                        }


                        txtTdsValue.Text = ((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)).ToString();
                        if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                        {
                            txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                        {
                            txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                        }
                        if (Convert.ToDouble(txttransporter.Text) > 0)
                        {
                            txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txttransporter.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtMaterial.Text) > 0)
                        {
                            txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtMaterial.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtOthers.Text) > 0)
                        {
                            txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtOthers.Text)).ToString();
                        }


                        if ((TxtTDSPer.Text != "0.00") && (TxtTDSPer.Text != ""))
                        {
                            //if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                            //{
                            if (ChkTdsWithoutservice.Checked == true)
                            {
                                txtServiceTaxAmt.Text = (Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)).ToString();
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
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - (Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtTDSAmt.Text));
                        TxtNetTot.Text = NetAmt.ToString();

                        //}
                        //else if (CmbPurBillType.Text == "1st Stage Dealer")
                        //{
                        //    NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        //    TxtNetTot.Text = NetAmt.ToString();
                        //}
                        //else if (CmbPurBillType.Text == "2nd Stage Dealer")
                        //{
                        //    NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        //    TxtNetTot.Text = NetAmt.ToString();
                        //}
                        

                    }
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

             
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSerTaxPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtSerTaxPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtSerTaxPer.Text)))
                    {
                        txtSerTaxPer.Text = "";

                        txtSerTaxPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtSerTaxPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtServicetaxDescription_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ServiceTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void txtEdPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtEdPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtEdPer.Text)))
                    {
                        txtEdPer.Text = "";

                        txtEdPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtEdPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtCessPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtCessPer.Text)))
                    {
                        TxtCessPer.Text = "";
                        TxtCessPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtCessPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtShCessPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtShCessPer.Text)))
                    {
                        TxtShCessPer.Text = "";
                        TxtShCessPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtCessPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRndED_Click(object sender, EventArgs e)
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                Double TaxAmt, TaxTot;
                TaxTot = Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                if (ChkRndED.Checked == true)
                {
                    txtEdAmount.Text = SW.STRndFormatNo(Convert.ToDouble(txtEdAmount.Text), 0).ToString();
                    TxtCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtCessAmt.Text), 0).ToString();
                    TxtShCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtShCessAmt.Text), 0).ToString();
                    TxtSTAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtSTAmt.Text), 0).ToString();
                    TxtDiscountAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtDiscountAmt.Text), 0).ToString();
                    TxtPackingForwardingAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtPackingForwardingAmt.Text), 0).ToString();
                }
                else
                {
                    // GridCalculate();
                    GridCalculateNetTotal();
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

        private void ChkRndED_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SalesTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void TxtSTPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSTPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtSTPer.Text)))
                    {
                        TxtSTPer.Text = "";
                        TxtSTPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtSTPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtSTPer.Text)))
                    {
                        TxtSTPer.Text = "";
                        TxtSTPer.Focus();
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

        private void TxtFormRecvDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFormRecvDt);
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

        private void TxtFormRecvDt_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtFormRecvDt.Text != "")
                {
                    if (TxtFormRecvDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtFormRecvDt.Text);
                        TxtFormRecvDt.Clear();
                        TxtFormRecvDt.Focus();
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

        private void DTP7_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFormRecvDt.Text = Convert.ToDateTime(DTP7.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOtherCharge_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtOtherCharge.Text), e);
                txtOthers.SelectAll();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackingForwardingAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtPackingForwardingAmt.Text), e);
                

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscountAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtDiscountAmt.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscountAmt_Validated(object sender, EventArgs e)
        {
            try
            {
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

        private void TxtTotTax_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                TxtTotTax.ReadOnly = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotTax_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTotTax_Validated(object sender, EventArgs e)
        {
            try
            {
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

        private void txtTdsTypeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("TDSType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void TxtTDSPer_KeyPress(object sender, KeyPressEventArgs e)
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
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtTDSPer.Text), e);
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
                        //txtTdsAccCode.Text = "";
                        //txtTdsAccName.Text = "";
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

        private void txtTdsAccCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TDSAccount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void txtTdsAccCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("TDSAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void txtTdsAccCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void GridCalculateNetTotal()
        {
            //   Digit();
            SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
            Double NetAmt, TotTax;
            if (TxtOtherCharge.Text == "")
            {
                TxtOtherCharge.Text = "0.00";
            }

            NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) - (Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtTDSAmt.Text)));
            TxtNetTot.Text = NetAmt.ToString();
            TxtRndAmt.Text = NetAmt.ToString();
            TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
            TxtTotTax.Text = TotTax.ToString();
            //}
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

        private void txtOthers_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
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

        private void linkLabel2_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            CmbSTType.Text = "";
            txtSaleTaxName.Text = "";
            txtSaleTaxCode.Text = "";
            TxtSTPer.Text = "0.00";
            TxtSTAmt.Text = "0.00";
            txtLedgeNameSaleTax.Text = "";
            txtLedgeCodeSaleTax.Text = "";
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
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
        }

        private void lnkServiceClear_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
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
        }

        private void txtServiceValue_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String Amtwords;
                //Amtwords = SW.SWAmtToWord(Convert.ToString(TxtNetTot.Text));
                //TxtAmountWords.Text = Amtwords.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar.ToString() == "\r")
            {
                txtServiceValue.Focus();
            }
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
            
                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtAdvance.Text)).ToString();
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

        private void txtEdPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtEdPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtEdPer.Text)))
                    {
                        txtEdPer.Text = "";

                        txtEdPer.Focus();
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

        private void TxtCessPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCessPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtCessPer.Text)))
                    {
                        TxtCessPer.Text = "";
                        TxtCessPer.Text = "";
                        TxtCessPer.Focus();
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

        private void TxtShCessPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtShCessPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtShCessPer.Text)))
                    {
                        TxtShCessPer.Text = "";
                        TxtShCessPer.Text = "";
                        TxtShCessPer.Focus();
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

        private void GrdBankPayment_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            //if (GrdBankPayment.Rows.Count > 1)
            //{
            //    int r = GrdBankPayment.RowCount;
            //    allow = Convert.ToString(GrdBankPayment.Rows[r - 2].Cells[3].Value);
            //}
            //if ((Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) != "") && (GrdBankPayment.CurrentRow.Cells[0].Value != null))
            //{
            //    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = false;
            //    string status = Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value);
            //    if ((status == "TO") && (GrdBankPayment.CurrentRow.ToString() == (GrdBankPayment.RowCount - 2).ToString()))
            //    {
            //        GrdBankPayment.CurrentRow.Cells[1].Value = TxtPaidByCode.Text;
            //        GrdBankPayment.CurrentRow.Cells[2].Value = TxtPaidByName.Text;
            //        GrdBankPayment.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
            //    }
            //}
            //Double _Amount, _GridAmount, _TotalAmt;
            //_Amount = 0; _TotalAmt = 0;
            //for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
            //{
            //    if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
            //    {
            //        _Amount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
            //        GrdBankPayment.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
            //        _GridAmount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[3].Value);
            //        GrdBankPayment.Rows[i].Cells[3].Value = _GridAmount;
            //        _TotalAmt = _TotalAmt + _GridAmount;
            //        TotalVal = _TotalAmt.ToString();
            //    }
            //    else if ((Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "TO") && (GrdBankPayment.CurrentRow.ToString() == (GrdBankPayment.RowCount - 2).ToString()))
            //    {
            //        GrdBankPayment.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
            //    }
            //}

            AccountTotalCal();
            CalculateBankAmount();
        }

        private void GrdCostCentre_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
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

            DataGridViewCell currCell = GrdCostCentre.Rows[e.RowIndex].Cells[1];

            DataGridViewCell prevCell = GrdCostCentre.Rows[e.RowIndex - 1].Cells[1];


            if ((currCell.Value == prevCell.Value) || (currCell.Value != null && prevCell.Value != null && currCell.Value.ToString() == prevCell.Value.ToString()))
            {

                e.Value = string.Empty;

                e.FormattingApplied = true;

            }
        }

        private void GrdCostCentre_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            //e.AdvancedBorderStyle.Bottom = DataGridViewAdvancedCellBorderStyle.None;



            // Ignore column and row headers and first row

            if (e.RowIndex < 1 || e.ColumnIndex < 0)

                return;
            if (e.ColumnIndex == 0 || e.ColumnIndex == 2 || e.ColumnIndex == 3 || e.ColumnIndex == 4)
            {
                return;
            }

            DataGridViewCell currCell = GrdCostCentre.Rows[e.RowIndex].Cells[1];

            DataGridViewCell prevCell = GrdCostCentre.Rows[e.RowIndex - 1].Cells[1];

            if ((currCell.Value == prevCell.Value) || (currCell.Value != null && prevCell.Value != null && currCell.Value.ToString() == prevCell.Value.ToString()))
            {

                e.AdvancedBorderStyle.Top = DataGridViewAdvancedCellBorderStyle.None;

            }

            else
            {

                e.AdvancedBorderStyle.Top = e.AdvancedBorderStyle.Top;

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
                if (Flag_D_C_BR == 1)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value = "Credit";
                }
                else
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value = "Debit";
                }
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;

                //GrdSupplierPayment.Rows[e.RowIndex].Cells[2].Value = TxtVocherDate.Text;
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
                Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", GrdBankPayment.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text, GrdSupplierPayment.CurrentRow.Cells[1].Value.ToString());
                if (Dt.Rows.Count > 0)
                {
                    MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                    GrdSupplierPayment.CurrentRow.Cells[1].Value = "";
                }
            }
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

        private void GrdBankPayment_CellLeave_1(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "TO")
            {
                if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "")
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = false;
                }
                else
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
                CalculateBankAmount();
            }
            else if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[0].Value) == "BY")
            {
                if (Convert.ToString(GrdBankPayment.CurrentRow.Cells[1].Value) != "")
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = false;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdBankPayment.CurrentRow.Cells[3].ReadOnly = true;
                    GrdBankPayment.CurrentRow.Cells[4].ReadOnly = true;
                }
                CalculateBankAmount();   
            }
        }

        private void TxtTDSPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void EnterLeave()
        {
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
            TxtSBillNo.ForeColor = Color.Gray;
            TxtSBillNo.Text = "Press F1 For Help";
            this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
            this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
        }

        private void txtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void txtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtLocCode.Clear();
                    TxtSLocationName.Clear();
                }
               // e.Handled = true;
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsAccname_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SAccountName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void txtsAccname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SAccountName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void txtsAccname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SAccountName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void TxtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SBillNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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

        private void TxtSBillNo_Enter(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
                TxtSBillNo.ForeColor = Color.Black;
            }
        }

        private void TxtSBillNo_Leave(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text.Length == 0)
            {
                TxtSBillNo.Text = "Press F1 For Help";
                TxtSBillNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSBillNo.Clear();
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

        private void TxtSBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SBillNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankPayments");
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
                    TxtSBillNo.Clear();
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtSLocationName.Clear();
            TxtsAcccode.Clear();
            EnterLeave();
            FillGrid("");
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Process");
            Emp1();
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

            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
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
            if (TxtSBillNo.Text == "")
            {
                TxtSBillNo.ForeColor = Color.Gray;
                TxtSBillNo.Text = "Press F1 For Help";
                this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
                this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
            }
        }

        private void TxtSubTotal_Enter(object sender, EventArgs e)
        {
            TxtSubTotal.SelectAll();
        }

        private void txtServiceValue_Enter(object sender, EventArgs e)
        {
            txtServiceValue.SelectAll();
        }

        private void TxtAdvance_Enter(object sender, EventArgs e)
        {
            TxtAdvance.SelectAll();
        }

        private void txtTaxableValuePer_Enter(object sender, EventArgs e)
        {
            txtTaxableValuePer.SelectAll();
        }

        private void txtProviderPer_Enter(object sender, EventArgs e)
        {
            txtProviderPer.SelectAll();
        }

        private void txtRecipientPer_Enter(object sender, EventArgs e)
        {
            txtRecipientPer.SelectAll();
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

        private void TxtSTPer_Enter(object sender, EventArgs e)
        {
            TxtSTPer.SelectAll();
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

        private void TxtTDSPer_Enter(object sender, EventArgs e)
        {
            TxtTDSPer.SelectAll();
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
            txtServiceTaxAmt.SelectAll();
        }

        private void txtOthers_KeyPress(object sender, KeyPressEventArgs e)
        {
            txtOthers.SelectAll();
        }


        private void AutoFillTDSValue(string PartyCode)
        {

            DataTable dtservice = new DataTable();
            dtservice = BL.SelectPurDetails(PartyCode, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
            if (dtservice.Rows.Count > 0)
            {
                string TDSAffected = "";
                string TDSCategory = "";
                if (dtservice.Rows[0]["TDSAffected"].ToString() != "")
                {
                    TDSAffected = dtservice.Rows[0]["TDSAffected"].ToString();
                }
                cmbtds.Text = TDSAffected.ToString();
                //if (TDSAffected == "YES")
                //{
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
                //}
                //else 
                //{
                //    TxtTDSPer.Text = "0";
                //    txtTdsAccCode.Text = "";
                //    txtTdsAccName.Text = "";
                //    txtTdsTypeCode.Text = "";
                //    txtTdsTypeName.Text = "";
                //    txtTdsValue.Text = "0";
                
                //}
            }



        }

        private void GrdSupplierPayment_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            //if (e.ColumnIndex == 5)
            //{

            //    bool SelectVal = Convert.ToBoolean(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
            //    if (SelectVal == true)
            //    {
            //        GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
            //    }

            //    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
            //    {
            //        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
            //    }
            //    CallSubTotal();
            //    CalculateDifference();
            //    if (TxtTotalAmount1.Text == "") TxtTotalAmount.Text = "0.00";
            //    if (txtAmount.Text == "") txtAmount.Text = "0.00";

                //if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value)))
                //{
                //    if ((Convert.ToDouble(TxtTotalAmount1.Text) > Convert.ToDouble(txtAmount.Text)))
                //    {
                //        MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);

                //    }
                //}
        
           // }

            //txtAmount.Text = TxtTotalAmount1.Text;

        }

        private void GrdSupplierPayment_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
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
                else
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    }
                }


                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                }

                
                    DefaultSelectTDS(e.ColumnIndex);
                CallSubTotal();
                CalculateDifference();

            }
        }

        private void GrdSupplierPayment_KeyPress(object sender, KeyPressEventArgs e)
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount.Text), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;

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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[2].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[3].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].ReadOnly = true;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[7].ReadOnly = true;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].ReadOnly = true;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = false;
                }


            }
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtFreight), e);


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
            for (int i = 0; i < GrdBankPayment.Rows.Count-1; i++)
            {

                AccCode = Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value);

                Status = Convert.ToString(SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                if (Status == "YES")
                {
                    ChkQty = false;
                    int intCount = DtDataBills.Rows.Count;

                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdBankPayment.Rows[i].Cells[1].Value.ToString())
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
                    int intCount = DtCostCenter.Rows.Count;
                    ChkQty = false;

                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {

                            if (DtCostCenter.Rows[intCount - 1][1].ToString() == GrdBankPayment.Rows[i].Cells[1].Value.ToString())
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
            TxtNetTot.Text = "0.0";

            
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

            dt = BL.SelectLedgerValue(TxtAccountYear.Text, "AccountMonth", AccountCode, Convert.ToDateTime(txtFromDt.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtToDt.Text).ToString("MM/dd/yyyy"), "MonthWise", TxtLocationCode.Text);
            if (dt.Rows.Count > 0)
            {
                txtLedgerValue.Text = dt.Rows[0]["Value"].ToString();
            }
        }


        private void AutoFillServiceValue(string PartyCode)
        {

            DataTable dtservice = new DataTable();
            dtservice = BL.SelectPurDetails(PartyCode, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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

        private void cmbtds_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (cmbtds.Text == "YES")
            //{
            //    AutoFillTDSValue(Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value));
            //}
            //else
            //{
            //    TxtTDSPer.Text = "0";
            //    txtTdsAccCode.Text = "";
            //    txtTdsAccName.Text = "";
            //    txtTdsTypeCode.Text = "";
            //    txtTdsTypeName.Text = "";
            //    txtTdsValue.Text = "0";
            //}
        }

        private void TdsEnable()
        {
            //cmbtds.Enabled = true;
            //txtTdsTypeCode.Enabled = true;
            //txtTdsTypeName.Enabled = true;
            //txtTdsValue.Enabled = true;
            //TxtTDSPer.Enabled = true;
            //TxtTDSAmt.Enabled = true;
            //txtTdsAccCode.Enabled = true;
            //txtTdsAccName.Enabled = true;
            //linkLabel3.Enabled = true;
        }

        private void GrdBankPayment_Validated(object sender, EventArgs e)
        {
            //cmbtds.Text = "";
            //txtTdsTypeCode.Text = "";
            //txtTdsTypeName.Text = "";
            //txtTdsValue.Text = "0.00";
            //TxtTDSPer.Text = "0.00";
            //TxtTDSAmt.Text = "0.00";
            //txtTdsAccCode.Text = "";
            //txtTdsAccName.Text = "";
            TdsEnable();
            string PartyCode = "";
            for (int i = 0; i < GrdBankPayment.RowCount - 1; i++)
            {
                string Data = Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value);
                if (Data.Contains("VC"))
                {
                    PartyCode = GrdBankPayment.Rows[i].Cells[1].Value.ToString();
                    DataTable dtservice = new DataTable();
                    AutoFillServiceValue(PartyCode);
                    dtservice = BL.SelectPurDetails(PartyCode, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dtservice.Rows.Count > 0)
                    {
                        //cmbtds.Enabled = false;
                        //txtTdsTypeCode.Enabled = false;
                        //txtTdsTypeName.Enabled = false;
                        //txtTdsValue.Enabled = false;
                        //TxtTDSPer.Enabled = false;
                        //TxtTDSAmt.Enabled = false;
                        //txtTdsAccCode.Enabled = false;
                        //txtTdsAccName.Enabled = false;
                        //linkLabel3.Enabled = false;
                        AutoFillTDSValue(PartyCode);
                        CalculateBankAmount();
                    }
                }
            }   
        }

        private void TxtNetTot_TextChanged(object sender, EventArgs e)
        {
            //String Amtwords;
            //Amtwords = SW.SWAmtToWord(Convert.ToString(TxtNetTot.Text));
            //TxtAmountWords.Text = Amtwords.ToString();
            CalculateBankAmount();
        }

        private void CalculateBankAmount()
         {
            String Amtwords;
            if (GrdBankPayment.Rows.Count > 0)
            {
                Double Amount, ChequeAmt = 0;
                for (int i = 0; i < GrdBankPayment.Rows.Count; i++)
                {
                    Amount = 0;
                    String AccName = "";
                    AccName = SW.SWGet_NameTwo("AccCode", "Tbl_CashBank", "Account", "Bank A/C", "AccCode", Convert.ToString(GrdBankPayment.Rows[i].Cells[1].Value));
                    if (AccName == TxtPaidByCode.Text)
                    {
                        Amount = Convert.ToDouble(GrdBankPayment.Rows[i].Cells[4].Value);
                        ChequeAmt = ChequeAmt + Amount;
                    }
                }
                TxtChequeAmt.Text = ChequeAmt.ToString();
                string amtwords = Convert.ToDouble(TxtChequeAmt.Text).ToString("0.00");
                Amtwords = SW.SWAmtToWord(Convert.ToString(amtwords));
                TxtAmountWords.Text = Amtwords.ToString();

            }
        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Bank Payment");
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP5.Enabled = false;
            string Bank = VoucherNo;
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_BankPaymentHt", "VoucherNo", VoucherNo);
            TxtVocherNo.Text = Bank.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            txtCodeGen.Text = SW.SWGet_Name("Codegen", "Tbl_BankPaymentHt", "VoucherNo", Bank);
            DisplayHeaderTable(Bank, "SelectHd");
            DisplayDtTable(Bank, "SelectDt");
            DtDataBills = new DataTable();
            DtDataBills = BL.SelectBankPayments(VoucherNo, "SelectDtBill", "", TxtVocherDate.Text, "", "", TxtLocationCode.Text, "");
            DtCostCenter = new DataTable();
            DtCostCenter = BL.SelectBankPayments(VoucherNo, "SelectPaymentCost", "", "", "", "", TxtLocationCode.Text, "");
            TxtPaidByCode.Focus();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void txtNarration_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
        }

        private void txtNarration_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
        }

        private void txtNarration_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void txtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "BankPaymentLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                        txtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                    }
                }
                else if (e.Alt && e.KeyCode == Keys.L)
                {
                    if(GrdBankPayment.Rows[0].Cells[1].Value != null)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value)))
                        {
                            string Acccode = Convert.ToString(GrdBankPayment.Rows[0].Cells[1].Value);
                            Dt = BL.SelectNarration("", "BankPaymentLastLedger", Acccode);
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

        private void FrmBankPayments_KeyDown(object sender, KeyEventArgs e)
        {

        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlBankPayment, e);
            base.OnKeyDown(e);
          
        }

        private void TxtVocherDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //e.Handled = true;
            try
            {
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdBankPayment_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1)
            {
                if (e.ColumnIndex == 0 && GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                {
                    string a = "acdefghijklmnopqrsuvwxyz";
                    string b = a.ToUpper();
                    Regex objAlphaPattern = new Regex(a);
                    Regex objAlphaPattern1 = new Regex(b);

                    if (objAlphaPattern.IsMatch(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                    {
                        GrdBankPayment.Columns[e.ColumnIndex].Selected = false;
                        GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                    }
                    else
                    {
                        string asad = Convert.ToString(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                        string coval = Convert.ToString(GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                        if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                        {
                            GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            if (Convert.ToString(GrdBankPayment.Rows[e.RowIndex].Cells[1].Value) != "")
                            {
                                GrdBankPayment.Rows[e.RowIndex].Cells[1].Value = "";
                                GrdBankPayment.Rows[e.RowIndex].Cells[2].Value = "";
                                GrdBankPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                GrdBankPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            }
                        }
                        else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                        {
                            GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            if (Convert.ToString(GrdBankPayment.Rows[e.RowIndex].Cells[1].Value) != "")
                            {
                                GrdBankPayment.Rows[e.RowIndex].Cells[1].Value = "";
                                GrdBankPayment.Rows[e.RowIndex].Cells[2].Value = "";
                                GrdBankPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                GrdBankPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            }
                            else
                            {
                                GrdBankPayment.Rows[e.RowIndex].Cells[1].Value = TxtPaidByCode.Text;
                                GrdBankPayment.Rows[e.RowIndex].Cells[2].Value = TxtPaidByName.Text;
                                GrdBankPayment.Rows[e.RowIndex].Cells[4].Value = Convert.ToDouble(TxtTotalDebit.Text) - Convert.ToDouble(TxtTotalCredit.Text);
                                GrdBankPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            }
                        }
                    }
                }
            }
        }

        private void TxtShCessAmt_TextChanged(object sender, EventArgs e)
        {

        }

    }
}
