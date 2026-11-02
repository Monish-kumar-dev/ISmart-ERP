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
    public partial class FrmBankReceipt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult,SLocationCode;
        int IntIncNo;
        bool ChkFlag = true;
        
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        Double PTotalDebitAmount = 0;
        string ChkAccountCode = "";
        string ChkByTo = "";
        DataTable DtCostCenter = new DataTable();
        DataTable DtAllocateCostCentre = new DataTable();
        DataTable DtDataBills = new DataTable();
        DataTable DtAllocateBills = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        string FlagG = "BR";
        int MsgFlag = 0;
      
        public FrmBankReceipt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            DTP3.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            //DTP3.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            DTP4.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            //DTP4.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            watermark();


            DataTable DtAutoSelect = new DataTable();
            DtAutoSelect = BL.SelectBankReceipts("", "AutoComplete1", "", "", "", "", "");
            SW.SWSetAutoCompletecomboBox(CmbReceiptType, DtAutoSelect);

            //CmbReceiptType.AutoCompleteCustomSource.AddRange
            //(new string[] {"Advance(Cheque)","Cash","Cheque","NEFT"});
            //CmbReceiptType.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            //CmbReceiptType.AutoCompleteSource = AutoCompleteSource.CustomSource;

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

        private void watermark()
        {
            try
            {

                txtLocCode.ForeColor = Color.Gray;
                txtLocCode.Text = "Press F1 For Help";
                this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);

            TxtSVoucherNo.ForeColor = Color.Gray;
            TxtSVoucherNo.Text = "Press F1 For Help";
            this.TxtSVoucherNo.Leave += new System.EventHandler(this.TxtSVoucherNo_Leave);
            this.TxtSVoucherNo.Enter += new System.EventHandler(this.TxtSVoucherNo_Enter);

            txtSAccName.ForeColor = Color.Gray;
            txtSAccName.Text = "Press F1 For Help";
            this.txtSAccName.Leave += new System.EventHandler(this.txtSAccName_Leave);
            this.txtSAccName.Enter += new System.EventHandler(this.txtSAccName_Enter);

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
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        FlagG = "BR";
                        TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtVoucherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                            string strmaxdate = "";
                            strmaxdate = SW.SWGetMaxDate("Tbl_BankReceiptHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                            if (strmaxdate.ToString() != "")
                                TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                        }
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");

                        if (MdlAuto.AccSerialNo == 0)
                        {
                            IntIncNo = SW.SWGetMaxCodeThree("Tbl_BankReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            IntIncNo = SW.SWGetMaxCode1("Tbl_BankReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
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
        private void Codegennew()
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                        {

                            FlagG = "BR";
                            txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                            if (MdlAuto.AccSerialNo == 0)
                            {
                                IntIncNo = SW.SWGetMaxCodeThree("Tbl_BankReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                IntIncNo = SW.SWGetMaxCode1("Tbl_BankReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        }
                        else
                        {
                            TxtVoucherDate.Text = "";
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
        
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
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
                    FlagG = "BR";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        IntIncNo = SW.SWGetMaxCodeThree("Tbl_BankReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        IntIncNo = SW.SWGetMaxCode1("Tbl_BankReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                     
                }  
                
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;//+ '/' + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Narration", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("ByTo", typeof(string)));
                DtData.Columns.Add(new DataColumn("CrAmount", typeof(string)));
              
                for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["VoucherNo"] = Convert.ToString(com);
                    DRow["ByTo"] = Convert.ToString(GridBankReceipt.Rows[i].Cells[0].Value);
                    DRow["AccountCode"] = Convert.ToString(GridBankReceipt.Rows[i].Cells[1].Value);
                    DRow["AccountName"] = Convert.ToString(GridBankReceipt.Rows[i].Cells[2].Value);
                    DRow["Amount"] = Convert.ToString(GridBankReceipt.Rows[i].Cells[3].Value);
                    DRow["CrAmount"] = Convert.ToString(GridBankReceipt.Rows[i].Cells[4].Value);
                    DRow["Narration"] = Convert.ToString(GridBankReceipt.Rows[i].Cells[5].Value);
                    DRow["LocationCode"] = TxtLocationCode.Text;
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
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
                DtAllocateBills = DtDataBills;
                DtAllocateCostCentre = DtCostCenter;

                dt = BL.BankReceipts(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, TxtVoucherNo.Text.ToString().Substring(0, 5), TxtDepositedCode.Text, TxtDepositedName.Text, txtTotalAmount.Text,
                TxtAmountInWords.Text, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, CmbReceiptType.Text,TxtAccountCode.Text,TxtAccountName.Text,
                TxtDDChequeNo.Text,TxtNEFTNo.Text,TxtBankCode.Text,TxtBankName.Text,TxtTotalAmount1.Text,txtTotalCredit.Text,SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                FlagType, DtAllocate, DtAllocateBills, DtAllocateCostCentre, TxtLocationCode.Text,txtNarration.Text);

                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "BR", "Delete");

                
                //if (ChkCancel.Checked == false)
                //{
                //    //for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
                //    //{
                //    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, TxtDepositedCode.Text, "", txtTotalAmount.Text, Convert.ToString(GridBankReceipt.Rows[0].Cells[1].Value), TxtDDChequeNo.Text, txtNarration.Text, "BR", "", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", Convert.ToString(GridBankReceipt.Rows[0].Cells[0].Value), "", "0", FlagType, "0");
                //    //}
                //}
                //else
                //{
                //     DeleteDtData = new DataTable();
                //    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "BR", "Delete");
                //}

                if (ChkCancel.Checked == false)
                {
                    if (CmbReceiptType.Text != "Advance Adjustment")
                    {

                        for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
                        {
                            if (Convert.ToString(GridBankReceipt.Rows[i].Cells[0].Value) == "BY")
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, Convert.ToString(GridBankReceipt.Rows[i].Cells[1].Value), "", Convert.ToString(GridBankReceipt.Rows[i].Cells[3].Value), TxtDepositedName.Text, TxtDDChequeNo.Text, txtNarration.Text, "BR", "", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", TxtDepositedCode.Text, "", "0", FlagType, "0");
                            }
                            else
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text,"",Convert.ToString(GridBankReceipt.Rows[i].Cells[1].Value), Convert.ToString(GridBankReceipt.Rows[i].Cells[4].Value), Convert.ToString(GridBankReceipt.Rows[0].Cells[2].Value), TxtDDChequeNo.Text, txtNarration.Text, "BR", "", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", Convert.ToString(GridBankReceipt.Rows[0].Cells[1].Value), "", "0", FlagType, "0");
                            }

                        }
                    }
                }
                else
                {
                     DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "BR", "Delete");
                }

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    //if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //{
                    //    SW.PrintRpt("BankReceipt.rpt", "Tbl_BankReceiptHt", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    //}

                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GridBankReceipt.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    DtDataBills.Rows.Clear();
                    GrpCheque.Visible = false;
                    SW.SWCntrlsClear(this);
                    txtTotalAmount.Text = "0.0";
                    TxtTotalAmount1.Clear();
                    TxtAmountInWords.Clear();
                    CmbReceiptType.SelectedIndex = -1;
                    TxtDDChequeNo.Clear();
                    TxtTotalDebit.Clear();
                    txtTotalCreditValue.Clear();

                    MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report2 = new FrmRptView("Reports//BankReceipt.rpt", ("({Tbl_BankReceiptHt.VoucherNo} = '") +  voucherno + "')", "Bt", "", "", 0, "");
                        Report2.Show();
                    }
                    
                   

                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    SW.SetFunctionalrights("Accounts", "Bank Receipt");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP2.Enabled = true;
                    TxtLocationCode.Focus();
                    LblDDChequeNo.Visible = false;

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
                    if (InnerGridChk() == false)
                    {
                        return;
                    }
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                                
                if (TxtDDChequeNo.Text != "" &&  StrAction == "Save")
                {
                    DataTable dr = BL.SelectBankReceipts(TxtDDChequeNo.Text, "DDCheque", "", "", "", Convert.ToString(GridBankReceipt.Rows[0].Cells[1].Value), "");
                    if (dr.Rows.Count > 0)
                    {
                        MessageBox.Show("ChequeNo is already Exist");
                        TxtDDChequeNo.Clear();
                        return;
                    }
                }
                AccountTotalCal();
                
                
                if (txtTotalAmount.Text == "") txtTotalAmount.Text = "0.00";
                if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";

                if (Convert.ToDouble(txtTotalAmount.Text) != Convert.ToDouble(TxtTotalAmount1.Text))
                {
                    MessageBox.Show("Total Amount Missmatch", CompanyName);
                    return;
                }

                if (Convert.ToDouble(TxtTotalDebit.Text) != Convert.ToDouble(txtTotalCreditValue.Text))
                {
                    MessageBox.Show("Total Debit && Credit Amount Missmatch", CompanyName);
                    return;
                }

                if (CmbReceiptType.Text=="")
                {
                    MessageBox.Show("Receipt Type Should Not Be Empty", CompanyName);
                    return;
                }
                if (TxtDepositedCode.Text == "")
                {
                    MessageBox.Show("Deposited Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    TxtDepositedCode.Focus();
                }  
                
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdBankReceipt))
                    {
                        if (StrAction == "Update")
                        {
                            if (MdlAuto.AccountEditable == 0)
                            {
                                if (ChkMovedBills(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BR") == false)
                                {
                                    return;
                                }
                            }
                            else if (MdlAuto.AccountEditable == 1)
                            {
                                if (ChkMovedBills(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BR") == false)
                                {
                                    if (SW.ChkAccountsValueUpdate(GridBankReceipt, PTotalDebitAmount, ChkAccountCode, ChkByTo) == false)
                                    {
                                        MessageBox.Show("Party value Should not be Changed", SW.strCompanyName);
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


        private bool InnerGridChk()
        {
            bool ChkQty = true;

            for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
            {
                string AccCode = Convert.ToString(GridBankReceipt.Rows[i].Cells[1].Value);
                double Amount = Convert.ToDouble(GridBankReceipt.Rows[i].Cells[4].Value);

                int intCount = DtDataBills.Rows.Count;
                double totalamount = 0, CrTotal = 0, dblTotal = 0, NewReffTotal = 0, NewReffDebitTotal=0;

                DataTable dts = new DataTable();
                String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GridBankReceipt.Rows[i].Cells[1].Value));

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

                    totalamount = (((dblTotal - CrTotal) + NewReffTotal) - NewReffDebitTotal); 
                    if (Math.Round(Amount, 2) != Math.Round(totalamount, 2))
                    {
                        ChkQty = false;
                        MessageBox.Show("Billreference Amount Not Matched", SW.strCompanyName);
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
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                SW.SetFunctionalrights("Accounts", "Bank Receipt");
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrpCheque.Visible = false;
                    GridBankReceipt.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    DtDataBills.Clear();
                    StrAction = "Save";
                    DTP2.Enabled = true;
                    txtTotalAmount.Text = "0.0";
                    TxtLocationCode.Focus();
                    TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtTotalAmount1.Clear();
                    TxtAmountInWords.Clear();
                    TxtTotalDebit.Clear();
                    txtTotalCreditValue.Clear();
                    CmbReceiptType.SelectedIndex = -1;
                    TxtDDChequeNo.Clear();
                    LblDDChequeNo.Visible = false;

                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    
                }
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
                    case "Receby":
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Bank A/C'", "Receby", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Cheque":
                        SW.SWComSearch("select distinct a.ChequeNo,a.customercode,b.CustomerName from ViwChequePending a, ViwAllVendors b where  a.CustomerCode=b.customerCode and a.ChequeNo<>''", "Cheque", "ChequeNo", "a.CustomerCode", this, "where", "Cheque No", "Customer Code", "Asc", "b.CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                
                    
                    case "Account":
                        //SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account Where AccCode not in (Select CustomerCode From Tbl_CustomerHt)", "Account", "AccCode", "AccName", this, "Where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.AccCode,a.AccName,b.Branch from Tbl_Account a left join Tbl_CustomerHt b on a.AccCode=b.CustomerCode where Accyear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0 ", "Account", "a.AccCode", "a.AccName", this, "where", "Account Code", "Account Name", "Asc", "b.Branch", "Branch", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Receipt":
                    //    SW.SWComSearch("select distinct A.VoucherNo,A.VoucherDate,A.TotalAmount,B.LocationCode,B.LocationName from Tbl_BankReceiptHt A,Tbl_Location B WHERE A.AccountYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = B.LocationCode", "Receipt", "A.VoucherNo", "A.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "A.TotalAmount", "Total Amount", "B.LocationName", "Location Name", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "Cust":
                        //SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Cust", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account where AccHead ='SUNDRY DEBTORS' and   isnull(inactivestatus,0)=0 and openbal>0", "Cust", "AccCode", "AccName", this, "Where", "CustomerCode Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                  
                    case "ACCode":
                        if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                        {
                            SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Cash A/C'", "ACCode", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "NEFT" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance Adjustment")
                        {
                            SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Bank A/C'", "ACCode", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        if ((Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "SWOT" || (Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "ADMIN")
                        {
                            SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                            SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Loct":
                        string str1 = "select Distinct LocationCode,LocationName from(select a.DepositedCode as Accountcode,a.DepositedName as AccountName,a.AccountYear,a.VoucherDate,a.VoucherNo,a.LocationCode,b.LocationName from Tbl_BankReceiptHt a,Tbl_Location b where a.LocationCode=b.LocationCode union  select a.AccountCode as AccountCode,a.AccountName as AccountName,b.AccountYear,b.VoucherDate,a.VoucherNo,b.LocationCode,c.LocationName from Tbl_BankReceiptDt a,Tbl_BankReceiptHt b,Tbl_Location c where a.VoucherNo=b.VoucherNo and b.LocationCode=c.LocationName ) a where  AccountYear= '" + MdlAuto.StrAccYear + "' and VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVoucherNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "VoucherNo=" + "'" + TxtSVoucherNo.Text + "'";
                        }
                        if (txtSAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "Accountcode=" + "'" + txtSAccCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "Loct", "LocationCode", "LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Receipt":
                        string str2 = "select Distinct VoucherNo,VoucherDate from(select a.DepositedCode as Accountcode,a.DepositedName as AccountName,a.AccountYear,a.VoucherDate,a.VoucherNo,a.LocationCode,b.LocationName from Tbl_BankReceiptHt a,Tbl_Location b where a.LocationCode=b.LocationCode union select a.AccountCode as AccountCode,a.AccountName as AccountName,b.AccountYear,b.VoucherDate,a.VoucherNo,b.LocationCode,c.LocationName from Tbl_BankReceiptDt a,Tbl_BankReceiptHt b,Tbl_Location c where a.VoucherNo=b.VoucherNo and b.LocationCode=c.LocationName ) a where   AccountYear= '" + MdlAuto.StrAccYear + "' and VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + txtLocCode.Text + "'";
                        }
                        if (txtSAccCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "Accountcode=" + "'" + txtSAccCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "Receipt", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "AccountName":
                        string str = "select Distinct Accountcode,AccountName from (select DepositedCode as Accountcode,DepositedName as AccountName,AccountYear,VoucherDate,VoucherNo,LocationCode from Tbl_BankReceiptHt union  select a.AccountCode as AccountCode,a.AccountName as AccountName,b.AccountYear,b.VoucherDate,a.VoucherNo,b.LocationCode from Tbl_BankReceiptDt a,Tbl_BankReceiptHt b where a.VoucherNo=b.VoucherNo  ) a where  AccountYear= '" + MdlAuto.StrAccYear + "' and VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                       
                        if (txtLocCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "LocationCode=" + "'" + txtLocCode.Text + "'";
                        }
                        if (TxtSVoucherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "VoucherNo=" + "'" + TxtSVoucherNo.Text + "'";
                        }

                        SW.SWComSearch(str, "AccountName", "Accountcode", "AccountName", this, "where", "Account code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
                    case "Receipt":
                        TxtSVoucherNo.Text = FrmView.listvar;
                        SLocationCode = FrmView.ListSubVar2;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar; 
                        break;

                    case "Loct":
                        txtLocCode.Text = FrmView.listvar;

                        txtLocName.Text = FrmView.ListSubVar;
                        break;
                    case "AccountName":
                        txtSAccCode.Text = FrmView.listvar;

                        txtSAccName.Text = FrmView.ListSubVar;
                        break;
                    

                    case "Cheque":
                        TxtDDChequeNo.Text = FrmView.listvar;
                        txtNarration.Text = "Cheque No." + "" + FrmView.listvar;
                        break;

                    case "ACCode":
                        if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                        {
                            TxtAccountCode.Text = FrmView.listvar;
                            TxtAccountName.Text = FrmView.ListSubVar;

                        }
                        else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "NEFT" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance Adjustment")
                        {
                            TxtAccountCode.Text = FrmView.listvar;
                            TxtAccountName.Text = FrmView.ListSubVar;

                            TxtBankCode.Text = FrmView.listvar;
                            TxtBankName.Text = FrmView.ListSubVar;
                        }
                        break;

                    case "Receby":
                        TxtDepositedCode.Text = FrmView.listvar;
                        TxtDepositedName.Text = FrmView.ListSubVar;
                        break;
                    case "Account":
                         int intCount = DtDataBills.Rows.Count;
                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (GridBankReceipt.CurrentRow.Cells[1].Value != null)
                            {
                                if (DtDataBills.Rows[intCount - 1][1].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString())
                                {
                                    DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                                }
                            }

                            intCount -= 1;
                        }
                    }
                        int RowCount = GridBankReceipt.RowCount;
                        if ((GridBankReceipt.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridBankReceipt, FrmView.listvar, 1))
                            {
                                RowCount = GridBankReceipt.RowCount;
                                GridBankReceipt.Rows.Add();
                                GridBankReceipt.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GridBankReceipt.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GridBankReceipt.Rows[RowCount - 1].Cells[3].Value="0.0";
                                GridBankReceipt.Rows[RowCount - 1].Cells[4].Value = "0.0";
                                GridBankReceipt.Rows[RowCount - 1].Cells[4].Selected = true;
                                GridBankReceipt.CurrentCell = GridBankReceipt.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridBankReceipt, FrmView.listvar, 1))
                            {
                                GridBankReceipt.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GridBankReceipt.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GridBankReceipt.CurrentRow.Cells[3].Value = "0.0";
                                GridBankReceipt.CurrentRow.Cells[4].Value = "0.0";
                                GridBankReceipt.CurrentRow.Cells[4].Selected = true;
                                GridBankReceipt.CurrentCell = GridBankReceipt.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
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

        private void FrmBankReceipt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNo(GrdBankReceipt);
                SW.SWRowHeaderNo(GridBankReceipt);
                SW.SWRowHeaderNo(GrdSupplierPayment);
                SW.SWRowHeaderNo(GrdCostCentre);

                SW.SWGridColor(GrdBankReceipt);
                SW.SWGridColor(GridBankReceipt);
                SW.SWGridColor(GrdSupplierPayment);
                SW.SWGridColor(GrdCostCentre);


                StrAction = "Save";
                SW.SetFunctionalrights("Accounts", "Bank Receipt");
                DTP2.Enabled = true;
                SW.SWFormButtonStatus(this, "Save");
                GrpCheque.Visible = false;
                //FillGrid();
                GrdSupplierPayment.Visible = true;
                txtTotalAmount.Text = "0.0";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                TxtLocationCode.Focus();

                //TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtVoucherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                //}

                DtCostCenter = new DataTable();
                DtCostCenter.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("AccCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("LocationCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterName", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("Amount", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtCostCenter.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtCostCenter.Columns.Add(new DataColumn("ByTo", typeof(String)));
                


                DtDataBills.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AgainstRef", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceAmount", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("CheckSelect", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AmountReceived", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("Balance", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("CrDr", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("VoucherNo2", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtDataBills.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtDataBills.Columns.Add(new DataColumn("ByTo", typeof(String)));
                DtDataBills.Columns.Add(new DataColumn("DueDays", typeof(int)));

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
        private void FrmBankReceipt_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Bank Receipt");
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

        private void FrmBankReceipt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdBankReceipt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdBankReceipt.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Receipt");
                        //FrmBankReceipt_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP2.Enabled = false;
                        TxtLocationName.Text = GrdBankReceipt.CurrentRow.Cells[7].Value.ToString();
                        TxtLocationCode.Text = GrdBankReceipt.CurrentRow.Cells[10].Value.ToString();
                        string Bank = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value);
                        TxtVoucherNo.Text = Bank.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        
                        DisplayHeaderTable(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value),"SelectHd");
                        DisplayDtTable(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplayBillTable(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "SelectDtBills");
                        DisplayCostCentre(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "SelectCostCentre");
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "BANK RECEIPT");
                        if (DTValue.Rows.Count > 0)
                        {
                            ChkByTo = DTValue.Rows[0]["ByTo"].ToString();
                            ChkAccountCode = DTValue.Rows[0]["AccountCode"].ToString();
                            PTotalDebitAmount = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PTotalDebitAmount = 0;
                        }
                        TbCtrlBankReceipt.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdBankReceipt.CurrentCell.ColumnIndex == 9)
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Receipt");
                        //FrmBankReceipt_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        {
                            if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                            {
                                if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                {
                                    if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                    {
                                        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "", "", "Debit Note"))
                                        {
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                String LocationCode = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[10].Value);
                                                DeleteDtData = BL.SelectBankReceipts(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", LocationCode);
                                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value), "Br", "Delete");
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
                                                FillGrid1();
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

        public void DisplayHeaderTable(String VoucherNo,String Type)
        {
            try
            {
                DataTable SelectDtData = new DataTable();
               // String LocationCode = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[10].Value);
                SelectDtData = BL.SelectBankReceipts(VoucherNo, Type,"", "","","",TxtLocationCode.Text);
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        txtCodeGen.Text = SelectDtData.Rows[i]["Codegen"].ToString();
                        TxtVoucherDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        TxtAccountYear.Text = SelectDtData.Rows[i]["AccountYear"].ToString();
                        TxtDepositedCode.Text = SelectDtData.Rows[i]["DepositedCode"].ToString();
                        TxtDepositedName.Text = SelectDtData.Rows[i]["DepositedName"].ToString();
                        TxtTotalAmount1.Text = SelectDtData.Rows[i]["TotalAmount"].ToString();
                        txtTotalAmount.Text = SelectDtData.Rows[i]["TotalAmount"].ToString();
                        TxtTotalAmount1.Text = SelectDtData.Rows[i]["TotalAmount1"].ToString();
                        txtTotalCredit.Text = SelectDtData.Rows[i]["TotalCredit"].ToString();
                        CmbReceiptType.Text = SelectDtData.Rows[i]["ReceiptType"].ToString();
                        TxtBankCode.Text = SelectDtData.Rows[i]["BankCode"].ToString();
                        TxtBankName.Text = SelectDtData.Rows[i]["BankName"].ToString();
                        TxtDDChequeNo.Text = SelectDtData.Rows[i]["DDChequeno"].ToString();
                        TxtNEFTNo.Text = SelectDtData.Rows[i]["NEFTNo"].ToString();
                        TxtAccountCode.Text = SelectDtData.Rows[i]["AccountCode"].ToString();
                        TxtAccountName.Text = SelectDtData.Rows[i]["AccountName"].ToString();
                        TxtAmountInWords.Text = SelectDtData.Rows[i]["AmountInWords"].ToString();
                        txtNarration.Text = SelectDtData.Rows[i]["Narration"].ToString();
                        if (SelectDtData.Rows[i]["Cancel"].ToString() == "1")
                        {
                            ChkCancel.Checked = true;
                        }
                        else
                        {
                            ChkCancel.Checked = false;
                        }
                        TxtCancelReason.Text = SelectDtData.Rows[i]["CancelReason"].ToString();
                        TxtLocationCode.Text = SelectDtData.Rows[i]["LocationCode"].ToString();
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

        public void DisplayDtTable(String VoucherNo,String Type)
        {
            try
            {
                GridBankReceipt.Rows.Clear();
                System.Data.DataTable SelectDtData = new System.Data.DataTable();
               // String LocationCode = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[10].Value);
                SelectDtData = BL.SelectBankReceipts(VoucherNo, Type,"","","","", TxtLocationCode.Text);
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GridBankReceipt.Rows.Add();
                        GridBankReceipt.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ByTo"].ToString();
                        GridBankReceipt.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["AccountCode"].ToString();
                        GridBankReceipt.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["AccountName"].ToString();
                        GridBankReceipt.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
                        GridBankReceipt.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["CrAmount"].ToString();
                        GridBankReceipt.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["Narration"].ToString();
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



        public void DisplayBillTable(String VoucherNo, String Type)
        {
            try
            {
                GrdSupplierPayment.Rows.Clear();
                System.Data.DataTable dt = new System.Data.DataTable();
                //String LocationCode = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[10].Value);
                dt = BL.SelectBankReceipts(VoucherNo, Type, "","","","",TxtLocationCode.Text);
                DtDataBills = dt;

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayCostCentre(String VocheNo, String Type)
        {
            try
            {
                GrdCostCentre.Rows.Clear();
                //string VocherNo = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[0].Value);
                //String LocationCode = Convert.ToString(GrdBankReceipt.CurrentRow.Cells[10].Value);
                dt = BL.SelectBankReceipts(VocheNo, "SelectCostCentre", "", "", "", "", TxtLocationCode.Text);
                DtCostCenter = dt;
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
                GrdBankReceipt.Rows.Clear();
                System.Data.DataTable selectDtData = new System.Data.DataTable();
                selectDtData = BL.SelectBankReceipts("", "FillGrid",SW.AccountYear().ToString() ,"","","","");
                if (selectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectDtData.Rows.Count; i++)
                    {
                        GrdBankReceipt.Rows.Add();
                        GrdBankReceipt.Rows[i].Cells[0].Value = selectDtData.Rows[i]["VoucherNo"].ToString();
                        GrdBankReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdBankReceipt.Rows[i].Cells[3].Value = selectDtData.Rows[i]["DepositedName"].ToString();
                        GrdBankReceipt.Rows[i].Cells[5].Value = selectDtData.Rows[i]["AccountName"].ToString();
                        GrdBankReceipt.Rows[i].Cells[6].Value = selectDtData.Rows[i]["TotalAmount"].ToString();

                        GrdBankReceipt.Rows[i].Cells[10].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdBankReceipt.Rows[i].Cells[10].Value.ToString());
                        GrdBankReceipt.Rows[i].Cells[7].Value = LocationName;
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
                GrdBankReceipt.Rows.Clear();
                System.Data.DataTable selectDtData = new System.Data.DataTable();
                selectDtData = BL.SelectBankReceipts("", "FillGrid1", SW.AccountYear().ToString(), "", "", "", "");
                if (selectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectDtData.Rows.Count; i++)
                    {
                        GrdBankReceipt.Rows.Add();
                        GrdBankReceipt.Rows[i].Cells[0].Value = selectDtData.Rows[i]["VoucherNo"].ToString();
                        GrdBankReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdBankReceipt.Rows[i].Cells[3].Value = selectDtData.Rows[i]["DepositedName"].ToString();
                        GrdBankReceipt.Rows[i].Cells[5].Value = selectDtData.Rows[i]["AccountName"].ToString();
                        GrdBankReceipt.Rows[i].Cells[6].Value = selectDtData.Rows[i]["TotalAmount"].ToString();

                        GrdBankReceipt.Rows[i].Cells[10].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdBankReceipt.Rows[i].Cells[10].Value.ToString());
                        GrdBankReceipt.Rows[i].Cells[7].Value = LocationName;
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
        private void GridBankReceipt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridBankReceipt, 0, 13);
                }

                if ((int)e.KeyCode == keyCode)
                {
                    if (GridBankReceipt.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    
                    SW.STRowDelete(GridBankReceipt);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridBankReceipt.Rows.Insert(GridBankReceipt.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GridBankReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBankReceipt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridBankReceipt.CurrentCell.ColumnIndex == 1)
                {
                    LblGrdF1Help.Visible = true;
                }
                else
                {
                    LblGrdF1Help.Visible = false;
                }

                #region Old Code
                //if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == null)
                //{
                //    GridBankReceipt.CurrentRow.Cells[1].ReadOnly = true;
                //    GridBankReceipt.CurrentRow.Cells[2].ReadOnly = true;
                //    GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                //}
                //else
                //{
                //    GridBankReceipt.CurrentRow.Cells[1].ReadOnly = false ;
                //    GridBankReceipt.CurrentRow.Cells[2].ReadOnly = false ;
                //    GridBankReceipt.CurrentRow.Cells[3].ReadOnly = false;
                //}

                #endregion


                LblRowInsert.Visible = true;
                if (GridBankReceipt.RowCount > 1)
                {
                    LblDeleteF2.Visible = true;
                }
                else
                {
                    LblDeleteF2.Visible = false;
                }

                if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "TO")
                {
                    if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "")
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = false;
                    }
                    else
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "BY")
                {
                    if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "")
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = false;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    }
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

        private void TbCtrlBankReceipt_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlBankReceipt.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GridBankReceipt.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    FillGrid1();
                    SW.SetFunctionalrights("Accounts", "Bank Receipt");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    watermark();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        GridBankReceipt.Rows.Clear();
                        GrdSupplierPayment.Rows.Clear();
                        TxtLocationCode.Focus();
                        StrAction = "Save";

                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                txtLocCode.Clear();
                txtLocName.Clear();
                TxtSVoucherNo.Clear();
                txtSAccCode.Clear();
                txtSAccName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                watermark();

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

        private void TxtSVoucherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Receipt");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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
                    TxtSVoucherNo.Clear();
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

        private void TxtSVoucherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Receipt");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSVoucherNo.Clear();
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

        private void TxtSVoucherNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSVoucherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVoucherNo.Text == "Press F1 For Help")
                {
                    TxtSVoucherNo.Text = "";
                    TxtSVoucherNo.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVoucherNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVoucherNo.Text.Length == 0)
                {
                    TxtSVoucherNo.Text = "Press F1 For Help";
                    TxtSVoucherNo.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtTotalAmount1.Text, e);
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
            Amtwords = SW.SWAmtToWord(Convert.ToString(txtTotalAmount.Text));
            TxtAmountInWords.Text = Amtwords.ToString();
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
                String Flg="Br";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVoucherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepositedCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Receby");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtDepositedCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Receby");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtDepositedCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Receby");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void SubTotal()
        {
            try
            {
                Double _Amount, _GridAmount, _TotalAmt,CrdAmt=0;
                _Amount = 0; _TotalAmt = 0;
                for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GridBankReceipt.Rows[i].Cells[3].Value);
                    GridBankReceipt.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GridBankReceipt.Rows[i].Cells[3].Value);
                    GridBankReceipt.Rows[i].Cells[3].Value = _GridAmount;
                    _TotalAmt = _TotalAmt + _GridAmount;
                    CrdAmt = CrdAmt + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[4].Value);
                }
                
                TxtTotalAmount1.Text = _TotalAmt.ToString();
                txtTotalAmount.Text = _TotalAmt.ToString();

                TxtTotalDebit.Text = _TotalAmt.ToString();
                txtTotalCreditValue.Text = CrdAmt.ToString();

                string amtwords = Convert.ToDouble(txtTotalAmount.Text).ToString("0.00");
                TxtAmountInWords.Text = SW.SWAmtToWord(amtwords);
  

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBankReceipt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;

                if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "TO")
                {
                    if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "")
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = false;
                    }
                    else
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "BY")
                {
                    if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "")
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = false;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                        GridBankReceipt.CurrentRow.Cells[3].ReadOnly = true;
                        GridBankReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }


                SubTotal();
                if (e.ColumnIndex == 4)
                {
                    if (Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[4].Value) > 0.00)
                    {
                        string CostCenterApplicable = "";
                        CostCenterApplicable = SW.SWGet_Name("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GridBankReceipt.CurrentRow.Cells[2].Value));
                        if (CostCenterApplicable == "YES")
                        {
                            if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[4].Value) > 0) // && GridBankReceipt.CurrentCell.ColumnIndex == 5)
                            {
                                GrdCostCentre.Visible = true;
                                grpCostCentre.BringToFront();

                                TxtCostCentreTotal.Text = GridBankReceipt.CurrentRow.Cells[4].Value.ToString();
                                int intCount = DtCostCenter.Rows.Count;
                                int intRow = 0;
                                if (intCount > 0)
                                {
                                    //int fnflg;
                                    //fnflg = 0;
                                    GrdCostCentre.Rows.Clear();
                                    for (int i = 0; i < intCount; i++)
                                    {
                                        if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                                        {
                                            GrdCostCentre.Rows.Add();
                                            GrdCostCentre.Rows[i].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                                            GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                                            GrdCostCentre.Rows[i].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                                            GrdCostCentre.Rows[i].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCentre.Rows[i].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                                            intRow++;
                                            //fnflg = 1;
                                        }
                                        else
                                        {
                                            dt = BL.SelectBankReceipts("", "FillCostCentre", "", "", "", "", TxtLocationCode.Text);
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
                                }
                                else
                                {
                                    GrdCostCentre.Rows.Clear();
                                    dt = BL.SelectBankReceipts(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "SelectCostCentre", "", "", "", "", "");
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
                                        dt = BL.SelectBankReceipts("", "FillCostCentre", "", "", "", "", TxtLocationCode.Text);
                                        GrdCostCentre.Rows.Clear();
                                        if (dt.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < dt.Rows.Count; i++)
                                            {
                                                GrdCostCentre.Rows.Add();
                                                GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                                GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                                                GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                                GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                                GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                            }
                                        }
                                    }
                                }
                            }
                        }
                        else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[4].Value) > 0)// && GridBankReceipt.CurrentCell.ColumnIndex == 4)
                        {
                            String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value));

                            if (dtbillref == "YES")
                            {
                                GrdSupplierPayment.Visible = true;
                                GrpBill.Visible = true;
                                GrpBill.BringToFront();
                                TxtBillTotal.Text = GridBankReceipt.CurrentRow.Cells[4].Value.ToString();
                                GrdSupplierPayment.Focus();
                                int intbillcount = 0;
                                GrdSupplierPayment.Focus();
                                if (DtDataBills.Rows.Count > 0)
                                {
                                    GrdSupplierPayment.Rows.Clear();

                                    for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                    {
                                        if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                                        {
                                            GrdSupplierPayment.Rows.Add();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["invoiceNo"].ToString();
                                            if (DtDataBills.Rows[i]["InvoiceDate"].ToString() != "")
                                            {
                                                GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                            GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                            intbillcount = intbillcount + 1;

                                            LockColumn(intbillcount);
                                        }

                                    }



                                    dt.Rows.Clear();
                                    dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim(), "PendingBills", TxtAccountYear.Text, GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), TxtVoucherDate.Text, DtDataBills);

                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdSupplierPayment.Rows.Add();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = "Against Ref.";
                                            GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                            if (dt.Rows[i]["BillDate"].ToString() != "")
                                            {
                                                GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                            intbillcount = intbillcount + 1;
                                            LockColumn(intbillcount);
                                        }


                                    }

                                    CallSubTotal();
                                    CalculateDifference();
                                }
                                else
                                {
                                    //  GrdSupplierPayment.Rows.Clear();
                                    dt.Rows.Clear();
                                    dt = BL.SelectBankReceipts(TxtVoucherDate.Text, "InvoiceBal", "", "", "", GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), "");
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdSupplierPayment.Rows.Add();
                                            GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                            GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                            if (dt.Rows[i]["BillDate"].ToString() != "")
                                            {
                                                GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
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

        private void GridBankReceipt_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridBankReceipt.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtSVoucherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Receipt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtDepositedCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblF1Help, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepositedCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = false;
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
                TxtVoucherDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                Codegennew();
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //               GrdBankReceipt.Rows.Clear();
                           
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtTo.Text.Length == 10)
            //            {
            //                GrdBankReceipt.Rows.Clear();
                           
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

        private void GridBankReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridBankReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankReceipt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    //if (SW.SWValidateDate(TxtVoucherDate.Text) == true)
                    //{
                        //Codegennew();
                        string strmaxdate = "";
                        strmaxdate = SW.SWGetMaxDate("Tbl_BankReceiptHt", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "","");
                        //if (strmaxdate != "")
                        //{
                        //    if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                        //    {
                        //        TxtVoucherDate.Text = "";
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

        private void DTP2_Leave(object sender, EventArgs e)
        {
                ////try
                ////{
                ////    string strmaxdate = "";
                ////    strmaxdate = SW.SWGetMaxDate("Tbl_BankReceiptHt", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                ////    if (strmaxdate != "")
                ////    {
                ////        if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                ////        {
                ////            TxtVoucherDate.Text = "";
                ////            MessageBox.Show("Invalid Date");
                ////        }
                ////    }
                ////}
                ////catch (Exception ex)
                ////{
                ////    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                ////    System.Diagnostics.StackFrame sf = st.GetFrame(0);
                ////    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                ////    MessageBox.Show(ex.Message.ToString());
                ////}
        }

        private void FrmBankReceipt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Bank Receipt", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Bank Receipt", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCancel.Checked == true)
                {
                    TxtCancelReason.Tag = "S Cancel Reaason";
                }
                else
                {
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


        private void CmbReceiptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    GrpAcc.Visible = true;
                    LblDDChequeNo.Visible = false;
                    TxtDDChequeNo.Visible = false;
                    //TxtAccountCode.Tag = "S Account Code";
                    TxtBankCode.Tag = "";
                }
                else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text=="NEFT")
                {
                    LblDDChequeNo.Visible = true;
                    TxtDDChequeNo.Visible = true;
                    //TxtBankCode.Tag = "S Bank Code";
                    TxtDDChequeNo.Tag = "S DD Cheque No";
                    TxtAccountCode.Tag = "";
                    LblNEFT.Visible = false;
                    TxtNEFTNo.Visible = false;
                    GrpCheque.Visible = true;
                    GrpAcc.Visible = false;
                }
                //else if (CmbReceiptType.Text == "NEFT")
                //{
                //    LblDDChequeNo.Visible = true;
                //    TxtDDChequeNo.Visible = true;
                //    //TxtBankCode.Tag = "S Bank Code";
                //    TxtDDChequeNo.Tag = "S DD Cheque No";
                //    TxtAccountCode.Tag = "";
                //    LblNEFT.Visible = false;
                //    TxtNEFTNo.Visible = false;
                //    GrpCheque.Visible = true;
                //    GrpAcc.Visible = false;
                //}
                else
                {
                    GrpAcc.Visible = false;
                    GrpCheque.Visible = false;
                    TxtBankCode.Tag = "";
                    TxtAccountCode.Tag = "";
                }

                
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
                        Callsearch("ACCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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
                    Callsearch("ACCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ACCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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
                SW.VisibleF1Hlp(TxtAccountCode, LblHelp1, 0);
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

        private void TxtBankCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ACCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtBankCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ACCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtBankCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ACCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtBankCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtBankCode, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBankCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AddInvoiceNo()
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




        private void SubTotalBill()
        {
            
        }

      




        private void txtTotalAmount_TextChanged(object sender, EventArgs e)
        {
            SubTotalBill();
        }

        private void GrdCustomerReceipt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            
        }

        private void GrdCustomerReceipt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
                LblBillDel.Visible = false;
                SubTotalBill();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustomerReceipt_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void GrdCustomerReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                   if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)

        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(TxtLocationName, LblF1Help, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblF1Help.Visible = false;
                CodeGen();
            }
        }

        private void GridBankReceipt_CellContentClick(object sender, DataGridViewCellEventArgs e)
         {
            try
            {
                if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[3].Value) > 0 && GridBankReceipt.CurrentCell.ColumnIndex == 5)
                {
                   GrdSupplierPayment.Visible = true;
                    GrpBill.Visible = true;
                    GrpBill.BringToFront();
                    TxtBillTotal.Text = txtTotalAmount.Text;
                    int intbillcount = 0;
                    if (DtDataBills.Rows.Count > 0)
                    {
                        GrdSupplierPayment.Rows.Clear();

                        for (int i = 0; i < DtDataBills.Rows.Count; i++)
                        {
                            if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                            {
                                GrdSupplierPayment.Rows.Add();
                                GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["invoiceNo"].ToString();
                                if (DtDataBills.Rows[i]["InvoiceDate"].ToString() != "")
                                {
                                    GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                }
                                GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                intbillcount = intbillcount + 1;
                            }
                        }
                        DtDataBills.Rows.Clear();
                    }
                    else
                    {
                        GrdSupplierPayment.Rows.Clear();
                        dt.Rows.Clear();
                        dt = BL.SelectBankReceipts(TxtVoucherDate.Text, "InvoiceBal", "", "", "", GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), "");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdSupplierPayment.Rows.Add();
                                GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                if (dt.Rows[i]["BillDate"].ToString() != "")
                                {
                                    GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                }
                                GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BalAmt"].ToString();
                                GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString(); 
                            }
                        }
                    }
                }
                else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[3].Value) > 0 && GridBankReceipt.CurrentCell.ColumnIndex == 5)
                {
                    GrdCostCentre.Visible = true;
                    grpCostCentre.BringToFront();

                    TxtCostCentreTotal.Text = txtTotalAmount.Text;
                    int intCount = DtCostCenter.Rows.Count;
                    int intRow = 0;
                    if (intCount > 0)
                    {
                        //int fnflg;
                        //fnflg = 0;
                        GrdCostCentre.Rows.Clear();
                        for (int i = 0; i < intCount; i++)
                        {
                            if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                            {
                                GrdCostCentre.Rows.Add();
                                GrdCostCentre.Rows[i].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                                GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                                GrdCostCentre.Rows[i].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                                GrdCostCentre.Rows[i].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                                GrdCostCentre.Rows[i].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                                intRow++;
                                //fnflg = 1;
                            }
                            else
                            {
                                dt = BL.SelectBankReceipts("", "FillCostCentre", "", "", "", "", TxtLocationCode.Text);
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
                    }
                    else
                    {
                        GrdCostCentre.Rows.Clear();
                        dt = BL.SelectBankReceipts(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "SelectCostCentre", "", "", "", "", "");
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
                            dt = BL.SelectBankReceipts("", "FillCostCentre", "", "", "", "", TxtLocationCode.Text);
                            GrdCostCentre.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdCostCentre.Rows.Add();
                                    GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                                    GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                    GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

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

        private void BtnBillOk_Click(object sender, EventArgs e)
        {
            try
            {

                if (string.IsNullOrEmpty(Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value)))
                {
                    MessageBox.Show("Check Account Code Main Grid", SW.strCompanyName);
                    return;
                }

                if (Convert.ToDouble(TxtBillTotal.Text) == Convert.ToDouble(TxtGrdBillTotal.Text))
                {
                    int intCount = DtDataBills.Rows.Count;
                    intCount = GrdSupplierPayment.Rows.Count;

                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }


                    DataRow DRowBill = null;
                    for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                    {
                        if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) > 0)
                        {
                            DRowBill = DtDataBills.NewRow();
                            DRowBill["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                            DRowBill["AccCode"] = GridBankReceipt.CurrentRow.Cells[1].Value.ToString();
                            DRowBill["AgainstRef"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value);
                            DRowBill["InvoiceNo"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value);
                            if (Convert.ToString(GrdSupplierPayment.Rows[i].Cells[2].Value) != "")
                            {
                                DRowBill["InvoiceDate"] = Convert.ToString(Convert.ToDateTime(GrdSupplierPayment.Rows[i].Cells[2].Value).ToString("dd/MMM/yyyy"));
                            }
                            else
                            {
                                DRowBill["InvoiceDate"] = Convert.ToString(Convert.ToDateTime("01/01/1900"));
                            }
                            DRowBill["InvoiceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[3].Value);
                            DRowBill["BalanceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[4].Value);
                            DRowBill["CheckSelect"] = Convert.ToInt16(GrdSupplierPayment.Rows[i].Cells[5].Value);
                            DRowBill["AmountReceived"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[6].Value);
                            DRowBill["Balance"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[8].Value);

                            DRowBill["CrDr"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value);
                            DRowBill["VoucherNo2"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[10].Value);
                            DRowBill["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                            DRowBill["RowNo"] = GridBankReceipt.CurrentRow.Index.ToString();
                            DRowBill["SlNo"] = Convert.ToInt32(i + 1);
                            DRowBill["DueDays"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[11].Value);
                            DtDataBills.Rows.Add(DRowBill);
                            DtAllocateBills = DtDataBills;
                        }
                    }
                    SubTotal();
                    GrpBill.SendToBack();
                    GrpWoBills.BringToFront();
                    GrdBankReceipt.Focus();
                }
                else
                {
                    MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnBillCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpButtons.Visible = true;
                GrpHead.Visible = true;
                grpCostCentre.Visible = true;
                GrdSupplierPayment.Visible = true;
                GrpBill.SendToBack();
                grpCostCentre.SendToBack();
                GrpWoBills.Visible = true;
                GrpWoBills.BringToFront();
                GrdBankReceipt.Focus();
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

        private void btnOk_Click(object sender, EventArgs e)
        {
            try
            {
                DtCostCenter.Rows.Clear();
                double Amount = 0;

                for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
                {
                    if (GrdCostCentre.Rows[i].Cells[4].Value != null)
                    {
                        Amount = Amount + Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value);
                    }
                }

                if (Convert.ToDouble(TxtGrdCostTotal.Text) == Amount)
                {
                    int intCount = GrdCostCentre.Rows.Count;
                    DataRow drRow;
                    DtCostCenter.Rows.Clear();
                    for (int i = 0; i < intCount - 1; i++)
                    {
                        if (GrdCostCentre.Rows[i].Cells[0].Value.ToString() != "")
                        {
                            drRow = DtCostCenter.NewRow();
                            drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                            drRow["AccCode"] = GridBankReceipt.CurrentRow.Cells[1].Value.ToString();
                            drRow["LocationCode"] = GrdCostCentre.Rows[i].Cells[0].Value.ToString();
                            drRow["CostCenterCode"] = GrdCostCentre.Rows[i].Cells[2].Value.ToString();
                            drRow["CostCenterName"] = GrdCostCentre.Rows[i].Cells[3].Value.ToString();
                            drRow["Amount"] = GrdCostCentre.Rows[i].Cells[4].Value.ToString();
                            drRow["RowNo"] = GridBankReceipt.CurrentRow.Index.ToString();
                            drRow["SlNo"] = i + 1;

                            DtCostCenter.Rows.Add(drRow);
                            DtAllocateCostCentre = DtCostCenter;
                        }
                    }
                    DtAllocateCostCentre = DtCostCenter;
                    grpCostCentre.SendToBack();
                    GrpWoBills.BringToFront();
                }
                else
                {
                    MessageBox.Show("Cost Center Amount Mismatch");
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

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdCostCentre.Rows.Clear();
                GrpButtons.Visible = true;
                GrpHead.Visible = true;
                GrpBill.Visible = true;
                GrpWoBills.Visible = true;
                GrdCostCentre.Visible = true;
                grpCostCentre.SendToBack();
                GrpWoBills.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCentre_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCostCentre.RowCount > 1)
            {
                LblCostDel.Visible = true;
            }
            else
            {
                LblCostDel.Visible = false;
            }

            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdCostCentre.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtGrdCostTotal.Text = (_TotalAmt.ToString());
        }

        private void GrdCostCentre_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdCostCentre, 0, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdCostCentre);
            }
        }

        private void GrdCostCentre_Leave(object sender, EventArgs e)
        {
            LblCostDel.Visible = false;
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

        private void CmbReceiptType_Enter(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text != "")
                {
                    GrpCheque.Visible = true;
                }
                else
                {
                    GrpCheque.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReceiptType_Leave(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text != "")
                {
                    GrpCheque.Visible = true;
                }
                else
                {
                    GrpCheque.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReceiptType_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CmbReceiptType_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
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

                    //if (txtTotalAmount.Text == "") txtTotalAmount.Text = "0.00";
                    //if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";

                    //if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value)))
                    //{
                    //    if ((Convert.ToDouble(TxtGrdBillTotal.Text) > Convert.ToDouble(txtTotalAmount.Text)))
                    //    {
                    //        MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                            
                    //    }
                    //}
        
                }
                
                if (e.ColumnIndex == 0)
                {
                    if (GrdSupplierPayment.Rows[e.RowIndex].Cells[0].Value == "New Ref.")
                    {
                        GrdSupplierPayment.Rows[e.RowIndex].Cells[1].Value = "Advance";
                        GrdSupplierPayment.Rows[e.RowIndex].Cells[3].Value = "0.00";
                        GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value = "0.00";
                    }
                }

                if (GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value != null)
                {
                    CallSubTotal();
                    CalculateDifference();
                }

                string RefType = Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value);
                if (RefType == "New Ref.")
                {

                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value)))
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Credit";
                    }
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = false;
                }
                else
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;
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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[11].ReadOnly = true;
                    }
                    else
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[1].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[2].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[3].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[7].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[11].ReadOnly = true;
                    }


                }


                LblRowInsert.Visible = false;
                 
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
            double NewDebitReffTotal = 0;

            for (int i = 0; i < GrdSupplierPayment.Rows.Count - 1; i++)
            {
                if (GrdSupplierPayment.Rows[i].Cells[6].Value != null)
                {
                    if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) != 0)
                    {

                        if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value)>0)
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
                        //else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Credit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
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
                        else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Credit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                        {
                            NewReffTotal = NewReffTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                        }
                        else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Debit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                        {
                            NewDebitReffTotal = NewDebitReffTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value));
                        }

                    }
                }
            }

            #region OldCode
            //if (dblTotal >= CrTotal)
            //{
            //    TxtGrdBillTotal.Text = (dblTotal - CrTotal).ToString();
            //}
            //else
            //{
            //    TxtGrdBillTotal.Text = (CrTotal - dblTotal).ToString();
                //}
            #endregion

            TxtGrdBillTotal.Text = (Math.Round((((dblTotal - CrTotal) + NewReffTotal) - NewDebitReffTotal),2)).ToString();
                


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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
                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)==0 )
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[11].ReadOnly = true;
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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = false;
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[11].ReadOnly = true;
                    }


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
                    //        MessageBox.Show("Received Amount Should Not Be Greater Than Balance Amount", SW.strCompanyName);
                    //        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = "0.0";

                    //    }
                    //}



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

                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value)))
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Credit";
                    }  
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = false;
                }
                else
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = false;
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
            
        }

        private void TxtVoucherDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdSupplierPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value =SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text));//GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                if (SelectVal == 1)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                }
                
             

                CallSubTotal();
                CalculateDifference();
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
                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value)))
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value = "Credit";
                }
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = false;
            }
             
            else
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;
            }

            if (e.ColumnIndex == 1)
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), "", GrdSupplierPayment.CurrentRow.Cells[1].Value.ToString());
                if (Dt.Rows.Count > 0)
                {
                    MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                    GrdSupplierPayment.CurrentRow.Cells[1].Value = "";
                }

            }


          
        }

        private void TxtDepositedCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GridBankReceipt_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridBankReceipt.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                FrmV.ShowDialog(this);
            }
        }

        private void txtNarration_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtVoucherDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtVoucherDate);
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

        private void GridBankReceipt_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

            if (e.RowIndex != -1)
            {
                if (e.ColumnIndex == 0 && GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                {
                    string a = "acdefghijklmnopqrsuvwxyz";
                    string b = a.ToUpper();
                    Regex objAlphaPattern = new Regex(a);
                    Regex objAlphaPattern1 = new Regex(b);

                    if (objAlphaPattern.IsMatch(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                    {
                        GridBankReceipt.Columns[e.ColumnIndex].Selected = false;
                        GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                    }
                    else
                    {
                        string asad = Convert.ToString(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                        string coval = Convert.ToString(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);

                        if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                        {

                            GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            GridBankReceipt.Rows[e.RowIndex].Cells[1].Value = TxtDepositedCode.Text;
                            GridBankReceipt.Rows[e.RowIndex].Cells[2].Value = TxtDepositedName.Text;
                            
                            Double TotalDebit = 0.00, TotalCredit = 0.00;
                            for (int i = 1; i < GridBankReceipt.RowCount - 1; i++)
                            {
                                TotalDebit = TotalDebit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[3].Value);
                                TotalCredit = TotalCredit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[4].Value);
                            }

                            TxtTotalDebit.Text = TotalDebit.ToString();
                            txtTotalCreditValue.Text = TotalCredit.ToString();

                            GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                        }
                        
                        
                        else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                        {
                            
                            GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            Double TotalDebit = 0.00, TotalCredit = 0.00;
                            for (int i = 1; i < GridBankReceipt.RowCount - 1; i++)
                            {
                                TotalDebit = TotalDebit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[3].Value);
                                TotalCredit = TotalCredit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[4].Value);
                            }

                            TxtTotalDebit.Text = TotalDebit.ToString();
                            txtTotalCreditValue.Text = TotalCredit.ToString();
                        }
                        else
                        {
                            MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                            GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }

                    }
                }
            }

            
            
            if (e.ColumnIndex == 4)
            {
                string CostCenterApplicable="";
                CostCenterApplicable = SW.SWGet_Name("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value));
                if (CostCenterApplicable == "YES")
                {
                    if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value)== "TO" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[4].Value) > 0) // && GridBankReceipt.CurrentCell.ColumnIndex == 5)
                    {
                        GrdCostCentre.Visible = true;
                        grpCostCentre.BringToFront();

                        TxtCostCentreTotal.Text = GridBankReceipt.CurrentRow.Cells[4].Value.ToString();
                        int intCount = DtCostCenter.Rows.Count;
                        int intRow = 0;
                        if (intCount > 0)
                        {
                            //int fnflg;
                            //fnflg = 0;
                            GrdCostCentre.Rows.Clear();
                            for (int i = 0; i < intCount; i++)
                            {
                                if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                                {
                                    GrdCostCentre.Rows.Add();
                                    GrdCostCentre.Rows[i].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                                    GrdCostCentre.Rows[i].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                                    GrdCostCentre.Rows[i].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                                    intRow++;
                                    //fnflg = 1;
                                }
                                else
                                {
                                    dt = BL.SelectBankReceipts("", "FillCostCentre", "", "", "", Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value), TxtLocationCode.Text);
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
                        }
                        else
                        {
                            GrdCostCentre.Rows.Clear();
                            dt = BL.SelectBankReceipts(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "SelectCostCentre",MdlAuto.StrAccYear, "", "", "", "");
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
                                dt = BL.SelectBankReceipts("", "FillCostCentre", MdlAuto.StrAccYear, "", "", Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value), TxtLocationCode.Text);
                                GrdCostCentre.Rows.Clear();
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdCostCentre.Rows.Add();
                                        GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                                        GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                        GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                    }
                                }
                            }
                        }
                    }
                }
               else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[4].Value) > 0)// && GridBankReceipt.CurrentCell.ColumnIndex == 4)
                //else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) != "" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[3].Value) > 0)// && GridBankReceipt.CurrentCell.ColumnIndex == 4)
               
                {
                    String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value));

                    if (dtbillref == "YES")
                    {
                        GrdSupplierPayment.Rows.Clear();
                        GrdSupplierPayment.Visible = true;
                        GrpBill.Visible = true;
                        GrpBill.BringToFront();
                        GrdSupplierPayment.Focus();
                        TxtBillTotal.Text = GridBankReceipt.CurrentRow.Cells[4].Value.ToString();
                        SohwLedgerValue(GridBankReceipt.CurrentRow.Cells[1].Value.ToString());
                        int intbillcount = 0;
                        if (DtDataBills.Rows.Count > 0)
                        {
                           // GrdSupplierPayment.Rows.Clear();
                            for (int i = 0; i < DtDataBills.Rows.Count; i++)
                            {
                                if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                                {
                                    if (DtDataBills.Rows[i]["AgainstRef"].ToString()!="")
                                    {
                                    GrdSupplierPayment.Rows.Add();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["invoiceNo"].ToString();
                                    if (DtDataBills.Rows[i]["InvoiceDate"].ToString() != "")
                                    {
                                        GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                    }
                                    GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                    GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                    intbillcount = intbillcount + 1;

                                    LockColumn(intbillcount);
                                    }
                                }
                            }


                            dt.Rows.Clear();
                            dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim(), "PendingBills", TxtAccountYear.Text,GridBankReceipt.CurrentRow.Cells[1].Value.ToString(),TxtVoucherDate.Text, DtDataBills);
                         
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSupplierPayment.Rows.Add();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = "Against Ref.";
                                    GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                    if (dt.Rows[i]["BillDate"].ToString() != "")
                                    {
                                        GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                    }
                                    GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                    GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                    intbillcount = intbillcount + 1;
                                    LockColumn(intbillcount);
                                }

                               
                            }

                            CallSubTotal();
                            CalculateDifference();
                        }
                        else
                        {
                           GrdSupplierPayment.Rows.Clear();
                            GrdSupplierPayment.Focus();
                            dt.Rows.Clear();
                            dt = BL.SelectBankReceipts(TxtVoucherDate.Text, "InvoiceBal",MdlAuto.StrAccYear, "", "", GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), "");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSupplierPayment.Rows.Add();
                                    GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                    GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                    if (dt.Rows[i]["BillDate"].ToString() != "")
                                    {
                                        GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                    }
                                    GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                }
                                 
                            }
                        }
                    }
                }
                
            }
        }

        private void SohwLedgerValue(string AccountCode)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }
            txtLedgerValue.Text = "";

            DataTable dt = new DataTable();

            dt = BL.SelectLedgerValue(TxtAccountYear.Text, "AccountMonth", AccountCode, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), "MonthWise","");
            if (dt.Rows.Count > 0)
            {
                txtLedgerValue.Text = dt.Rows[0]["Value"].ToString();

            }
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
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value)))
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

                TxtTotCredit.Text = Math.Round(CrTotal,2).ToString();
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

        private void LockColumn(int ColNo)
        {

            if (Convert.ToString(GrdSupplierPayment.Rows[ColNo].Cells[0].Value) == "Against Ref.")
            {
                GrdSupplierPayment.Rows[ColNo].Cells[0].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[1].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[2].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[3].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[4].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[5].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[6].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[7].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[8].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[9].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[10].ReadOnly = true;
                GrdSupplierPayment.Rows[ColNo].Cells[11].ReadOnly = true;
            }
            else
            {
                GrdSupplierPayment.Rows[ColNo].Cells[0].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[1].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[2].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[3].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[4].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[5].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[6].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[7].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[8].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[9].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[10].ReadOnly = false;
                GrdSupplierPayment.Rows[ColNo].Cells[11].ReadOnly = true;

                
            }
        }



        private void FrmBankReceipt_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbReceiptType.Focused)
                e.Handled = true;
        }

        private void CmbReceiptType1_Enter(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text != "")
                {
                    GrpCheque.Visible = true;
                }
                else
                {
                    GrpCheque.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReceiptType1_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CmbReceiptType1_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CmbReceiptType1_Leave(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text != "")
                {
                    GrpCheque.Visible = true;
                }
                else
                {
                    GrpCheque.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReceiptType1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    GrpAcc.Visible = true;
                    LblDDChequeNo.Visible = false;
                    TxtDDChequeNo.Visible = false;
                    TxtBankCode.Tag = "";
                    TxtDDChequeNo.Tag = "";
                }
                else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "NEFT")
                {
                    LblDDChequeNo.Visible = true;
                    TxtDDChequeNo.Visible = true;
                    TxtDDChequeNo.Tag = "S DD Cheque No";
                    TxtAccountCode.Tag = "";
                    LblNEFT.Visible = false;
                    TxtNEFTNo.Visible = false;
                    GrpCheque.Visible = true;
                    GrpAcc.Visible = false;
                }
              
                else
                {
                    GrpAcc.Visible = false;
                    GrpCheque.Visible = false;
                    TxtBankCode.Tag = "";
                    TxtAccountCode.Tag = "";
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }
        private void Emp()
        {
            try
            {
                if (txtLocCode.Text == "Press F1 For Help")
                {
                    txtLocCode.Text = "";
                }
                if (TxtSVoucherNo.Text == "Press F1 For Help")
                {
                    TxtSVoucherNo.Text = "";
                }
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
                if (txtLocCode.Text == "")
                {
                    txtLocCode.ForeColor = Color.Gray;
                    txtLocCode.Text = "Press F1 For Help";
                    this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                    this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);

                }
                if (TxtSVoucherNo.Text == "")
                {
                    TxtSVoucherNo.ForeColor = Color.Gray;
                    TxtSVoucherNo.Text = "Press F1 For Help";
                    this.TxtSVoucherNo.Leave += new System.EventHandler(this.TxtSVoucherNo_Leave);
                    this.TxtSVoucherNo.Enter += new System.EventHandler(this.TxtSVoucherNo_Enter);

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Fill()
        {
            try
            {

                System.Data.DataTable selectDtData = new System.Data.DataTable();
                selectDtData = BL.SelectBankReceipts(TxtSVoucherNo.Text, "BtnProcess", SW.AccountYear().ToString(), TxtFrom.Text, TxtTo.Text, txtSAccCode.Text, txtLocCode.Text);
                GrdBankReceipt.Rows.Clear();
                if (selectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectDtData.Rows.Count; i++)
                    {
                        GrdBankReceipt.Rows.Add();
                        GrdBankReceipt.Rows[i].Cells[0].Value = selectDtData.Rows[i]["VoucherNo"].ToString();
                        GrdBankReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdBankReceipt.Rows[i].Cells[3].Value = selectDtData.Rows[i]["DepositedName"].ToString();
                        GrdBankReceipt.Rows[i].Cells[5].Value = selectDtData.Rows[i]["AccountName"].ToString();
                        GrdBankReceipt.Rows[i].Cells[6].Value = selectDtData.Rows[i]["TotalAmount"].ToString();
                        GrdBankReceipt.Rows[i].Cells[10].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdBankReceipt.Rows[i].Cells[10].Value.ToString());
                        GrdBankReceipt.Rows[i].Cells[7].Value = LocationName;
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

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            Fill();
            Emp1();
        }

        private void txtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Loct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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
            try
            {
                if (txtLocCode.Text == "Press F1 For Help")
                {
                    txtLocCode.Text = "";
                    txtLocCode.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtLocCode.Text.Length == 0)
                {
                    txtLocCode.Text = "Press F1 For Help";
                    txtLocCode.ForeColor = Color.LightGray;
                }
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
                    Callsearch("Loct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtLocCode.Clear();
                    txtLocName.Clear();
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

        private void txtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Loct");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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
                    txtLocName.Clear();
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

        private void txtSAccName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AccountName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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

        private void txtSAccName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtSAccName.Text == "Press F1 For Help")
                {
                    txtSAccName.Text = "";
                    txtSAccName.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSAccName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtSAccName.Text.Length == 0)
                {
                    txtSAccName.Text = "Press F1 For Help";
                    txtSAccName.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSAccName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                    Callsearch("AccountName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                 else if (e.KeyChar == (int)Keys.Back)
                 {
                     txtSAccCode.Clear();
                     txtSAccName.Clear();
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

        private void txtSAccName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("AccountName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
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
                    txtSAccCode.Clear();
                    txtSAccName.Clear();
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value =SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text));//GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;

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
                    if (txtTotalAmount.Text == "") txtTotalAmount.Text = "0.00";
                    if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";

                    if ((Convert.ToDouble(TxtGrdBillTotal.Text) > Convert.ToDouble(TxtBillTotal.Text)))
                    {
                        MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                        return;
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[7].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = false;
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[10].ReadOnly = false;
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value =SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                }
                CallSubTotal();
                CalculateDifference();
                if (TxtBillTotal.Text == "") TxtBillTotal.Text = "0.00";
                if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";

                //if ((Convert.ToDouble(TxtGrdBillTotal.Text) > Convert.ToDouble(TxtBillTotal.Text)))
                //{
                //    MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                //    return;
                //}

            }

            
        }

        private void GrdSupplierPayment_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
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
               /* else
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                    {
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    }
                }*/


                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillTotal.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                }


                CallSubTotal();
                CalculateDifference();
            }
            
            
        }

        private void TxtGrdBillTotal_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtDDChequeNo_TextChanged(object sender, EventArgs e)
        {
         
        }

        private void TxtDDChequeNo_Leave(object sender, EventArgs e)
        {
            if (TxtDDChequeNo.Text != "")
            {
                if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Cheque")
                {
                    txtNarration.Text = "Cheque No." + "" + TxtDDChequeNo.Text;
                }
            }
        }

        private void TxtDDChequeNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Cheque")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            //Callsearch("Cheque");
                            //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                            //FrmV.ShowDialog(this);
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

        private void TxtDDChequeNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Cheque")
            //    {
            //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //        {
            //            Callsearch("Cheque");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
            //            FrmV.ShowDialog(this);
            //            e.Handled = true;
            //        }
            //        e.Handled = true;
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

        private void TxtDDChequeNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Cheque")
                {
                    //Callsearch("Cheque");
                    //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankReceipt");
                    //FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtDDChequeNo_Validated(object sender, EventArgs e)
        {
            if (TxtDDChequeNo.Text != "")
            {
                if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Cheque")
                {
                    txtNarration.Text = "Cheque No." + "" + TxtDDChequeNo.Text;
                }
            }
            if (TxtDDChequeNo.Text != "")
            {
                DataTable dr = BL.SelectBankReceipts(TxtDDChequeNo.Text, "DDCheque", "", "","",Convert.ToString(GridBankReceipt.Rows[0].Cells[1].Value), "");
                if (dr.Rows.Count > 0)
                {
                    MessageBox.Show("ChequeNo is already Exist");
                    TxtDDChequeNo.Clear();
                }
            }
        }

        private void GrdSupplierPayment_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
           
        }


        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
            {
                if (Convert.ToString(GridBankReceipt.Rows[i].Cells[2].Value) != "")
                {

                    TotalDebit = TotalDebit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[3].Value);
                    TotalCredit = TotalCredit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[4].Value);
                }
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            txtTotalCreditValue.Text = TotalCredit.ToString();
             
        }

        private void GridBankReceipt_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            AccountTotalCal();
     
        }

        private void BtnPend_Click(object sender, EventArgs e)
        {

          
        }

        private void PinClose_Click(object sender, EventArgs e)
        {
            //GrpCheqPend.Visible = false;
            GrpCheqPend.SendToBack();
        }

        private void BtnPend_Click_1(object sender, EventArgs e)
        {
            DataTable DM = new DataTable();
            DM = BL.BankReceiptPending(TxtVoucherDate.Text, "ChequeUpdate");   
            
            
            GrdCheqPend.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            dt = BL.BankReceiptPending("", "Pending");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    Double Amt = 0.00;
                    string invoice = "", invoiceDt="";
                    GrdCheqPend.Rows.Add();
                    GrdCheqPend[i + 1, 1] = dt.Rows[i]["CustomerCode"].ToString();
                    GrdCheqPend[i + 1, 2] = dt.Rows[i]["CustomerName"].ToString();
                    GrdCheqPend[i + 1, 3] = dt.Rows[i]["ChequeNo"].ToString();

                    dt1 = BL.BankReceiptPending(dt.Rows[i]["ChequeNo"].ToString(), "Invoice");
                    if (dt1.Rows.Count > 0)
                    {
                        for (int j = 0; j < dt1.Rows.Count; j++)
                        {
                            invoiceDt = dt1.Rows[0]["invoicedate"].ToString();
                            invoice = invoice + dt1.Rows[j]["InvoiceNo"].ToString() + ",";
                            Amt = Amt + Convert.ToDouble(dt1.Rows[j]["RoundAmount"].ToString());
                        }
                    }
                    GrdCheqPend[i + 1, 4] = Convert.ToDateTime(invoiceDt).ToString("dd/MM/yyyy");
                    GrdCheqPend[i + 1, 5] = invoice;
                    GrdCheqPend[i + 1, 6] = Amt.ToString();
                    GrdCheqPend[i + 1, 7] = "CLICK";
                }
            }
            GrpCheqPend.Visible = true;
            GrpCheqPend.BringToFront();
            SW.SWRowHeaderNocomp(GrdCheqPend);
        }

        private void GrdCheqPend_Click(object sender, EventArgs e)
        {
             int CurrentRow = GrdCheqPend.Row;
             if (GrdCheqPend.ColSel == 7)
             {
                 CmbReceiptType.Text="Cheque";
                 TxtDDChequeNo.Text = Convert.ToString(GrdCheqPend[CurrentRow, 3]);
                 GridBankReceipt.Rows.Clear();
                   GridBankReceipt.Rows.Add();
                    GridBankReceipt.CurrentRow.Cells[0].Value = "TO" ;
                    GridBankReceipt.CurrentRow.Cells[1].Value =  Convert.ToString(GrdCheqPend[CurrentRow, 1]);
                    GridBankReceipt.CurrentRow.Cells[2].Value =  Convert.ToString(GrdCheqPend[CurrentRow, 2]);
                    GridBankReceipt.CurrentRow.Cells[4].Value = Convert.ToString(GrdCheqPend[CurrentRow, 6]);
                    GrpCheqPend.SendToBack();
                    if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[4].Value) > 0)// && GridBankReceipt.CurrentCell.ColumnIndex == 4)
                    //else if (Convert.ToString(GridBankReceipt.CurrentRow.Cells[0].Value) != "" && Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value) != "" && Convert.ToDouble(GridBankReceipt.CurrentRow.Cells[3].Value) > 0)// && GridBankReceipt.CurrentCell.ColumnIndex == 4)
                    {
                        String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GridBankReceipt.CurrentRow.Cells[1].Value));

                        if (dtbillref == "YES")
                        {
                            GrdSupplierPayment.Visible = true;
                            GrpBill.Visible = true;
                            GrpBill.BringToFront();
                            GrdSupplierPayment.Focus();
                            TxtBillTotal.Text = GridBankReceipt.CurrentRow.Cells[4].Value.ToString();
                            SohwLedgerValue(GridBankReceipt.CurrentRow.Cells[1].Value.ToString());
                            int intbillcount = 0;
                            if (DtDataBills.Rows.Count > 0)
                            {
                                // GrdSupplierPayment.Rows.Clear();
                                for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                {
                                    if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GridBankReceipt.CurrentRow.Cells[1].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GridBankReceipt.CurrentRow.Index.ToString()))
                                    {
                                        if (DtDataBills.Rows[i]["AgainstRef"].ToString() != "")
                                        {
                                            GrdSupplierPayment.Rows.Add();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["invoiceNo"].ToString();
                                            if (DtDataBills.Rows[i]["InvoiceDate"].ToString() != "")
                                            {
                                                GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                                            GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = DtDataBills.Rows[i]["DueDays"].ToString();
                                            intbillcount = intbillcount + 1;

                                            LockColumn(intbillcount);
                                        }
                                    }
                                }


                                dt.Rows.Clear();
                                dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim(), "PendingBills", TxtAccountYear.Text, GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), TxtVoucherDate.Text, DtDataBills);

                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdSupplierPayment.Rows.Add();
                                        GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = "Against Ref.";
                                        GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                        if (dt.Rows[i]["BillDate"].ToString() != "")
                                        {
                                            GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                        }
                                        GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                        GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                        GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                        GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                        GrdSupplierPayment.Rows[intbillcount].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                        intbillcount = intbillcount + 1;
                                        LockColumn(intbillcount);
                                    }


                                }

                                CallSubTotal();
                                CalculateDifference();
                            }
                            else
                            {
                                GrdSupplierPayment.Rows.Clear();
                                GrdSupplierPayment.Focus();
                                dt.Rows.Clear();
                                dt = BL.SelectBankReceipts(TxtVoucherDate.Text, "InvoiceBal", MdlAuto.StrAccYear, "", "", GridBankReceipt.CurrentRow.Cells[1].Value.ToString(), "");
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdSupplierPayment.Rows.Add();
                                        GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                                        GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                        if (dt.Rows[i]["BillDate"].ToString() != "")
                                        {
                                            GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                        }
                                        GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BalAmt"].ToString();
                                        GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                        GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                        GrdSupplierPayment.Rows[i].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                        GrdSupplierPayment.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                    }

                                }
                            }
                        }
                    }

                    dt1 = BL.BankReceiptPending(TxtDDChequeNo.Text, "Invoice");
                  if (dt1.Rows.Count > 0)
                  {
                      for (int j = 0; j < dt1.Rows.Count; j++)
                      {
                          for (int i = 0; i < GrdSupplierPayment.Rows.Count; i++)
                          {
                              if (dt1.Rows[j]["InvoiceNo"].ToString()==Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value))
                              {
                                 GrdSupplierPayment.Rows[i].Cells[5].Value = Convert.ToInt16(1);
                                 GrdSupplierPayment.Rows[i].Cells[6].Value = GrdSupplierPayment.Rows[i].Cells[4].Value;

                              }

                          }


                      }
                  }
                  CallSubTotal();
                  CalculateDifference();
             }                
                


        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Bank Receipt");
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP2.Enabled = false;
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_BankReceiptHt", "VoucherNo", VoucherNo);
            TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "Locationcode", TxtLocationCode.Text);
            string Bank = VoucherNo;
            TxtVoucherNo.Text = Bank.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);

            DisplayHeaderTable(VoucherNo, "SelectHd");
            DisplayDtTable(VoucherNo, "SelectDt");
            DisplayBillTable(VoucherNo, "SelectDtBills");
            DisplayCostCentre(VoucherNo, "SelectCostCentre");
            TxtLocationCode.Focus();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void txtNarration_KeyDown(object sender, KeyEventArgs e)
        {

            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "BankReceiptLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    txtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GridBankReceipt.Rows[0].Cells[1].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GridBankReceipt.Rows[0].Cells[1].Value)))
                    {
                        string Acccode = Convert.ToString(GridBankReceipt.Rows[0].Cells[1].Value);
                        Dt = BL.SelectNarration("", "BankReceiptLastLedger", Acccode);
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
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlBankReceipt, e);
            base.OnKeyDown(e);
            
        }

        private void GridBankReceipt_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1)
            {
                if (e.ColumnIndex == 0 && GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                {
                    string a = "acdefghijklmnopqrsuvwxyz";
                    string b = a.ToUpper();
                    Regex objAlphaPattern = new Regex(a);
                    Regex objAlphaPattern1 = new Regex(b);

                    if (objAlphaPattern.IsMatch(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                    {
                        GridBankReceipt.Columns[e.ColumnIndex].Selected = false;
                        GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                    }
                    else
                    {
                        string asad = Convert.ToString(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                        string coval = Convert.ToString(GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);

                        if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                        {
                            GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            if (Convert.ToString(GridBankReceipt.Rows[e.RowIndex].Cells[1].Value) != "")
                            {
                                GridBankReceipt.Rows[e.RowIndex].Cells[1].Value = "";
                                GridBankReceipt.Rows[e.RowIndex].Cells[2].Value = "";
                                GridBankReceipt.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                GridBankReceipt.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            }
                        }
                        else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                        {

                            GridBankReceipt.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            if (Convert.ToString(GridBankReceipt.Rows[e.RowIndex].Cells[1].Value) != "")
                            {
                                GridBankReceipt.Rows[e.RowIndex].Cells[1].Value = "";
                                GridBankReceipt.Rows[e.RowIndex].Cells[2].Value = "";
                                GridBankReceipt.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                GridBankReceipt.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            }
                            Double TotalDebit = 0.00, TotalCredit = 0.00;
                            for (int i = 1; i < GridBankReceipt.RowCount - 1; i++)
                            {
                                TotalDebit = TotalDebit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[3].Value);
                                TotalCredit = TotalCredit + Convert.ToDouble(GridBankReceipt.Rows[i].Cells[4].Value);
                            }

                            TxtTotalDebit.Text = TotalDebit.ToString();
                            txtTotalCreditValue.Text = TotalCredit.ToString();
                        }
                    }
                }
            }
        }
    }
}
