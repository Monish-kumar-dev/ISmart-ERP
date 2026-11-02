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
    public partial class FrmCashReceipts : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        double PTotalAmount = 0;
        string ChkAccountCode = "";
        string ChkByTo = "";
        DataTable DtCostCenter = new DataTable();
        DataTable DtAllocateCostCentre = new DataTable();
        DataTable DtDataBills = new DataTable();
        DataTable DtAllocateBills = new DataTable();
        string FlagG = "Cr";

        public FrmCashReceipts()
        {
            InitializeComponent();

            new FormBorderizer(this.Controls);
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Help";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            TxtSVocherNo.ForeColor = Color.Gray;
            TxtSVocherNo.Text = "Press F1 For Help";
            this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
            this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

            txtSAccountName.ForeColor = Color.Gray;
            txtSAccountName.Text = "Press F1 For Help";
            this.txtSAccountName.Leave += new System.EventHandler(this.txtSAccountName_Leave);
            this.txtSAccountName.Enter += new System.EventHandler(this.txtSAccountName_Enter);

           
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
                        FlagG = "CR";
                        TxtVocherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtVocherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                            string strmaxdate = "";
                            strmaxdate = SW.SWGetMaxDate("Tbl_CashReceiptHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "", "");
                            if (strmaxdate.ToString() != "")
                                TxtVocherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                        }
                        txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");

                        if (MdlAuto.AccSerialNo == 0)
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            _intIncNo = SW.SWGetMaxCode1("Tbl_CashReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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
        private void CodeGennew()
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVocherDate.Text).ToString("MM/dd/yyyy")) == true)
                        {

                            FlagG = "CR";
                            txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                            if (MdlAuto.AccSerialNo == 0)
                            {
                                _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                _intIncNo = SW.SWGetMaxCode1("Tbl_CashReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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

        private void FrmCashReceipts_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdCashReceipts);
                SW.SWRowHeaderNo(GrdCashReceipts);
                SW.SWGridColor(GrdSCashReceipt);
                SW.SWRowHeaderNo(GrdSCashReceipt);

                SW.SWGridColor(GrdSupplierPayment);
                SW.SWRowHeaderNo(GrdSupplierPayment);
                SW.SWGridColor(GrdCostCentre);
                SW.SWRowHeaderNo(GrdCostCentre);

                DtCostCenter = new DataTable();
                DtCostCenter.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("AccCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("LocationCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterCode", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("CostCenterName", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("Amount", typeof(String)));
                DtCostCenter.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtCostCenter.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtDataBills.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("AgainstRef", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtDataBills.Columns.Add(new DataColumn("InvoiceDate", typeof(DateTime)));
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
                DtDataBills.Columns.Add(new DataColumn("DueDays", typeof(int)));
                SW.SetFunctionalrights("Accounts", "Cash Receipt");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP2.Enabled = true;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                FillGrid();
                CmbReceiptType.Text = "Cash";

                GrpWoBills.BringToFront();
                GrdCashReceipts.Visible = true;
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                TxtLocationCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashReceipts_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCashReceipts_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Cash Receipt");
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


                if (TxtTotalAmount.Text == "") TxtTotalAmount.Text = "0.00";
                if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";

                if (Convert.ToDouble(TxtTotalAmount.Text) != Convert.ToDouble(TxtTotalAmount1.Text))
                {
                    MessageBox.Show("Total Amount Missmatch", CompanyName);
                    return;
                }


               

                if (TxtVocherNo.Text == "")
                {
                    MessageBox.Show("Vocher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtVocherNo.Focus();
                }
                if (TxtReceivedByCode.Text == "")
                {
                    MessageBox.Show("Received By should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    TxtReceivedByCode.Focus();
                }  
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdCashReceipts))
                        {
                            if (SW.SWGridValidate(GrdSupplierPayment))
                            {
                                if (SW.SWGridValidate(GrdCostCentre))
                                {
                                    if (StrAction == "Update")
                                    {
                                        if (MdlAuto.AccountEditable == 0)
                                        {
                                            if (ChkMovedBills(TxtLocationCode.Text  + txtCodeGen.Text + TxtVocherNo.Text, "CR") == false)
                                            {
                                                return;
                                            }
                                        }
                                        else if (MdlAuto.AccountEditable == 1)
                                        {
                                            if (ChkMovedBills(TxtLocationCode.Text  + txtCodeGen.Text + TxtVocherNo.Text, "CR") == false)
                                            {
                                                if (SW.ChkAccountsValueUpdate(GrdCashReceipts, PTotalAmount, ChkAccountCode, ChkByTo) == false)
                                                {
                                                    MessageBox.Show("Total Amount " + MdlAuto.Msgdata, SW.strCompanyName);
                                                    return;
                                                }
                                            }
                                        }
                                    }
                                  /*  if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                                    {
                                        if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                                        {
                                            if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                            {
                                                if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                                {
                                                    if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                                    {*/
                                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                        {
                                                            ChangeRecord(StrAction);
                                                        }
                                                   /*   }
                                                }
                                            }
                                        }
                                    }*/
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Cash Receipt");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdCashReceipts.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    DtDataBills.Rows.Clear();
                    TxtTotalAmount.Text = "0.00";
                    TxtTotalAmount1.Text = "0.00";
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    DTP2.Enabled = true;
                    CmbReceiptType.Text = "Cash";
                    TxtLocationCode.Focus();
                    GrpWoBills.BringToFront();
                    TxtTotalAmount.Clear();
                    TxtAmountWords.Clear();
 
                }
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
                txtSLocationCode.Clear();
                txtSlocationName.Clear();
                TxtSVocherNo.Clear();
                TxtSAccountCode.Clear();
                txtSAccountName.Clear();



                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Help";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

                TxtSVocherNo.ForeColor = Color.Gray;
                TxtSVocherNo.Text = "Press F1 For Help";
                this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

                txtSAccountName.ForeColor = Color.Gray;
                txtSAccountName.Text = "Press F1 For Help";
                this.txtSAccountName.Leave += new System.EventHandler(this.txtSAccountName_Leave);
                this.txtSAccountName.Enter += new System.EventHandler(this.txtSAccountName_Enter);

              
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
                  
                    case "Receby":
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Cash A/C'", "Receby", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Account":
                       // SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account where AccHead ='SUNDRY DEBTORS' and openbal>0", "Account", "AccCode", "AccName", this, "Where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0 ", "Account", "AccCode", "AccName", this, "Where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Cust":
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account where AccHead ='SUNDRY DEBTORS' and   isnull(inactivestatus,0)=0  and openbal>0  and Accyear='" + MdlAuto.StrAccYear + "'", "Cust", "AccCode", "AccName", this, "Where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "AccountName":
                        string str = "select Distinct Accountcode,AccountName from(select ReceivedByCode as Accountcode,ReceivedByName as AccountName,AccountYear,VoucherDate,VoucherNo,LocationCode from Tbl_CashReceiptHt union  select a.AccountCode as AccountCode,a.AccountName as AccountName,b.AccountYear,b.VoucherDate,a.VoucherNo,b.LocationCode from Tbl_CashReceiptDt a,Tbl_CashReceiptHt b where a.VoucherNo=b.VoucherNo  ) a where  AccountYear= '" + MdlAuto.StrAccYear + "' and VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }

                        SW.SWComSearch(str, "AccountName", "Accountcode", "AccountName", this, "where", "Account code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Loct":
                        string str1 = "select Distinct LocationCode,LocationName from(select a.ReceivedByCode as Accountcode,a.ReceivedByName as AccountName,a.AccountYear,a.VoucherDate,a.VoucherNo,a.LocationCode,b.LocationName from Tbl_CashReceiptHt a,Tbl_Location b where a.LocationCode=b.LocationCode union  select a.AccountCode as AccountCode,a.AccountName as AccountName,b.AccountYear,b.VoucherDate,a.VoucherNo,b.LocationCode,c.LocationName from Tbl_CashReceiptDt a,Tbl_CashReceiptHt b,Tbl_Location c where a.VoucherNo=b.VoucherNo and b.LocationCode=c.LocationCode ) a where  AccountYear= '" + MdlAuto.StrAccYear + "' and VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSAccountCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "Accountcode=" + "'" + TxtSAccountCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "Loct", "LocationCode", "LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "CashReceipt":
                        string str2 = "select Distinct VoucherNo,VoucherDate from(select a.ReceivedByCode as Accountcode,a.ReceivedByName as AccountName,a.AccountYear,a.VoucherDate,a.VoucherNo,a.LocationCode,b.LocationName from Tbl_CashReceiptHt a,Tbl_Location b where a.LocationCode=b.LocationCode union  select a.AccountCode as AccountCode,a.AccountName as AccountName,b.AccountYear,b.VoucherDate,a.VoucherNo,b.LocationCode,c.LocationName from Tbl_CashReceiptDt a,Tbl_CashReceiptHt b,Tbl_Location c where a.VoucherNo=b.VoucherNo and b.LocationCode=c.LocationCode ) a where   AccountYear= '" + MdlAuto.StrAccYear + "' and VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSAccountCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "Accountcode=" + "'" + TxtSAccountCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "CashReceipt", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
                    case "CashReceipt":
                        TxtSVocherNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtVocherDate.Focus();
                        TxtReceivedByCode.Focus();
                        break;
                    case "Loct":
                        txtSLocationCode.Text = FrmView.listvar;

                        txtSlocationName.Text = FrmView.ListSubVar;
                        break;
                    case "AccountName":
                        TxtSAccountCode.Text = FrmView.listvar;

                        txtSAccountName.Text = FrmView.ListSubVar;
                        break; 


                    case "Receby":
                        TxtReceivedByCode.Text = FrmView.listvar;
                        TxtReceivedByName.Text = FrmView.ListSubVar;
                        GrdCashReceipts.Focus();
                        break;

                    case "Account":
                        int intCount = DtDataBills.Rows.Count;
                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                        int RowCount = GrdCashReceipts.RowCount;
                        if ((GrdCashReceipts.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdCashReceipts, FrmView.listvar, 1))
                            {
                                RowCount = GrdCashReceipts.RowCount;
                                GrdCashReceipts.Rows.Add();
                                GrdCashReceipts.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdCashReceipts.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdCashReceipts.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdCashReceipts.CurrentCell = GrdCashReceipts.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdCashReceipts, FrmView.listvar, 1))
                            {
                                GrdCashReceipts.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdCashReceipts.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdCashReceipts.CurrentRow.Cells[2].Selected = true;
                                GrdCashReceipts.CurrentCell = GrdCashReceipts.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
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
                }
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
                    FlagG = "CR";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_CashReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_CashReceiptHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                }
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text  + txtCodeGen.Text + TxtVocherNo.Text;// +"/" + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Narration", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdCashReceipts.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["VoucherNo"] = Convert.ToString(com);
                    DRow["AccountCode"] = Convert.ToString(GrdCashReceipts.Rows[i].Cells[0].Value);
                    DRow["AccountName"] = Convert.ToString(GrdCashReceipts.Rows[i].Cells[1].Value);
                    DRow["Amount"] = Convert.ToString(GrdCashReceipts.Rows[i].Cells[2].Value);
                    DRow["Narration"] = Convert.ToString(GrdCashReceipts.Rows[i].Cells[3].Value);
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

                dt = BL.cashReceipts(com.ToString(), TxtVocherDate.Text, TxtAccountYear.Text, TxtVocherNo.Text.ToString().Substring(0, 5), TxtReceivedByCode.Text, TxtReceivedByName.Text, TxtTotalAmount.Text,
                TxtAmountWords.Text, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, CmbReceiptType.Text, TxtAccountCode.Text, TxtAccountName.Text,
                TxtDDChequeNo.Text, TxtNEFTNo.Text, TxtBankCode.Text, TxtBankName.Text, TxtTotalAmount1.Text, txtTotalCredit.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocateBills, DtAllocateCostCentre, TxtLocationCode.Text, txtNarration.Text);

                //if (ChkWoBill.Checked == true)
                //{

                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "CR", "Delete");

                if (ChkCancel.Checked == false)
                {
                    //for (int i = 0; i < GridBankReceipt.RowCount - 1; i++)
                    //{
                    dt = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, TxtReceivedByCode.Text, "", TxtTotalAmount.Text, TxtReceivedByName.Text, TxtDDChequeNo.Text, txtNarration.Text, "CR", "", TxtAccountYear.Text, "", TxtVocherDate.Text, "0", Convert.ToString(GrdCashReceipts.Rows[0].Cells[0].Value), "", "0", FlagType, "0");
                    //}
                }
                else
                {
                    DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "CR", "Delete");
                }
                if (ChkCancel.Checked == false)
                {
                    if (CmbReceiptType.Text != "Advance Adjustment")
                    {

                        for (int i = 0; i < GrdCashReceipts.RowCount - 1; i++)
                        {
                            if (Convert.ToDouble(GrdCashReceipts.Rows[i].Cells[2].Value) > 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, "", Convert.ToString(GrdCashReceipts.Rows[i].Cells[0].Value), Convert.ToString(GrdCashReceipts.Rows[i].Cells[2].Value), TxtReceivedByName.Text, TxtDDChequeNo.Text, txtNarration.Text, "CR", "", TxtAccountYear.Text, "", TxtVocherDate.Text, "0", TxtReceivedByCode.Text, "", "0", FlagType, "0");
                            }

                        }
                    }
                }
                else
                {
                    DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "CR", "Delete");
                }


                //}

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text);
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdCashReceipts.Rows.Clear();
                    GrdSupplierPayment.Rows.Clear();
                    DtDataBills.Rows.Clear();
                    CmbReceiptType.Text = "Cash";
                    GrpWoBills.BringToFront();
                    TxtTotalAmount.Clear();
                    TxtAmountWords.Clear();
                    TxtTotalAmount1.Clear();
                    DTP2.Enabled = true;
                    if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report2 = new FrmRptView("Reports//CashReceipt.rpt", ("({Tbl_CashReceiptHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        Report2.Show();
                    }
                   
                    SW.SetFunctionalrights("Accounts", "Cash Receipt");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    DTP2.Enabled = true;
                    TxtLocationCode.Focus();
                   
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
                GrdCashReceipts.Rows.Clear();
               // string VocherNo = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value);
              //  String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
                dt = BL.SelectCashReceipts(VocheNo, "SelectDt", "", "", "", "", TxtLocationCode.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdCashReceipts.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCashReceipts.Rows.Add();
                        GrdCashReceipts.Rows[i].Cells[0].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdCashReceipts.Rows[i].Cells[1].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdCashReceipts.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
                        GrdCashReceipts.Rows[i].Cells[3].Value = dt.Rows[i]["Narration"].ToString();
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

        public void DisplayCostCentre(String VocheNo, String Type)
        {
            try
            {
                GrdCostCentre.Rows.Clear();
               // string VocherNo = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
                dt = BL.SelectCashReceipts(VocheNo, "SelectCostCentre", "", "", "", "", TxtLocationCode.Text);
                DtCostCenter = dt;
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

        public void DisplayHeaderTable(String VoucherNo, String Type)
        {
            try
            {
                DataTable SelectDtData = new DataTable();
              //  String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
                SelectDtData = BL.SelectCashReceipts(VoucherNo, "SelectHd", "", "", "", "", TxtLocationCode.Text);
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        txtCodeGen.Text = SelectDtData.Rows[i]["Codegen"].ToString();
                        TxtVocherDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        TxtAccountYear.Text = SelectDtData.Rows[i]["AccountYear"].ToString();
                        TxtReceivedByCode.Text = SelectDtData.Rows[i]["ReceivedByCode"].ToString();
                        TxtReceivedByName.Text = SelectDtData.Rows[i]["ReceivedByName"].ToString();
                        TxtTotalAmount1.Text = SelectDtData.Rows[i]["TotalAmount"].ToString();
                        TxtTotalAmount.Text = SelectDtData.Rows[i]["TotalAmount"].ToString();
                        TxtTotalAmount1.Text = SelectDtData.Rows[i]["TotalAmount1"].ToString();
                        txtTotalCredit.Text = SelectDtData.Rows[i]["TotalCredit"].ToString();
                        CmbReceiptType.Text = SelectDtData.Rows[i]["ReceiptType"].ToString();
                        TxtBankCode.Text = SelectDtData.Rows[i]["BankCode"].ToString();
                        TxtBankName.Text = SelectDtData.Rows[i]["BankName"].ToString();
                        TxtDDChequeNo.Text = SelectDtData.Rows[i]["DDChequeno"].ToString();
                        TxtNEFTNo.Text = SelectDtData.Rows[i]["NEFTNo"].ToString();
                        TxtAccountCode.Text = SelectDtData.Rows[i]["AccountCode"].ToString();
                        TxtAccountName.Text = SelectDtData.Rows[i]["AccountName"].ToString();
                        TxtAmountWords.Text = SelectDtData.Rows[i]["AmountInWords"].ToString();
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

        private void FillGrid()
        {
            try
            {
                GrdSCashReceipt.Rows.Clear();
                dt = BL.SelectCashReceipts("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCashReceipt.Rows.Add();
                        GrdSCashReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCashReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["ReceivedByName"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();


                        GrdSCashReceipt.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString(); ;
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashReceipt.Rows[i].Cells[10].Value.ToString());
                        GrdSCashReceipt.Rows[i].Cells[7].Value = LocationName;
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
                GrdSCashReceipt.Rows.Clear();
                dt = BL.SelectCashReceipts("", "FillGrid1", MdlAuto.StrAccYear, "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCashReceipt.Rows.Add();
                        GrdSCashReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCashReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["ReceivedByName"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();


                        GrdSCashReceipt.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString(); ;
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashReceipt.Rows[i].Cells[10].Value.ToString());
                        GrdSCashReceipt.Rows[i].Cells[7].Value = LocationName;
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
        public void DisplayBillTable(String VoucherNo, String Type)
        {
            try
            {
                GrdSupplierPayment.Rows.Clear();
                System.Data.DataTable dt = new System.Data.DataTable();
                //String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
                dt = BL.SelectCashReceipts(VoucherNo, Type, "", "", "", "", TxtLocationCode.Text);
                DtDataBills = dt;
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

        private void TxtSVocherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CashReceipt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                        Callsearch("CashReceipt");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void TxtSVocherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar!=(int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CashReceipt");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
           
        }

        private void GrdSCashReceipt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSCashReceipt.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Cash Receipt");
                        //FrmCashReceipts_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP2.Enabled = false;
                        TxtLocationName.Text = GrdSCashReceipt.CurrentRow.Cells[7].Value.ToString();
                        TxtLocationCode.Text = GrdSCashReceipt.CurrentRow.Cells[10].Value.ToString();
                        string Cash = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value);
                        TxtVocherNo.Text = Cash.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        DisplayHeaderTable(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplayBillTable(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "SelectDtBills");
                        DisplayCostCentre(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "SelectCostCentre");
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CASH RECEIPT");
                        if (DTValue.Rows.Count > 0)
                        {
                            ChkByTo = DTValue.Rows[0]["ByTo"].ToString();
                            ChkAccountCode = DTValue.Rows[0]["AccountCode"].ToString();
                            PTotalAmount = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PTotalAmount = 0;
                        }
                        TbCtrlCashReceipts.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSCashReceipt.CurrentCell.ColumnIndex == 9)
                    {
                        SW.SetFunctionalrights("Accounts", "Cash Receipt");
                        //FrmCashReceipts_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        {
                            if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                            {
                                if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                {
                                    if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                    {
                                        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                        {
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
                                                DeleteDtData = BL.SelectCashReceipts(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", LocationCode);

                                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[0].Value), "Cr", "Delete");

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

        private void GrdSCashReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCashReceipt);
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
                SW.SWRowHeaderNo(GrdSCashReceipt);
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
            //    if (TbCtrlCashReceipts.SelectedTab.Text == "Add")
            //    {

            //        if (StrAction != "Update")
            //        {
            //            SW.SWCntrlsClear(this);
            //            GrdCashReceipts.Rows.Clear();
            //            GrpBill.Visible = false;
            //            DTP2.Enabled = true;
            //            SW.SWFormButtonStatus(this, "Save");
            //            CodeGen();
            //            CmbReceiptType.Text = "Cash";
            //            TxtLocationCode.Focus();
            //        }
            //    }
                if (TbCtrlCashReceipts.SelectedTab.Text == "Edit")
                {
                   
                    SW.SWCntrlsClear(this);
                    GrdCashReceipts.Rows.Clear();
                    GrpBill.Visible = false;
                    DTP2.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbReceiptType.Text = "Cash";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    txtSLocationCode.ForeColor = Color.Gray;
                    txtSLocationCode.Text = "Press F1 For Help";
                    this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                    this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

                    TxtSVocherNo.ForeColor = Color.Gray;
                    TxtSVocherNo.Text = "Press F1 For Help";
                    this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                    this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

                    txtSAccountName.ForeColor = Color.Gray;
                    txtSAccountName.Text = "Press F1 For Help";
                    this.txtSAccountName.Leave += new System.EventHandler(this.txtSAccountName_Leave);
                    this.txtSAccountName.Enter += new System.EventHandler(this.txtSAccountName_Enter);
                    //TxtLocationCode.Focus();
                    FillGrid1();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Accounts", "Cash Receipt");                      
                        SW.SWCntrlsClear(this);
                        GrdCashReceipts.Rows.Clear();
                        DTP2.Enabled = true;
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        TxtLocationCode.Focus();
                        StrAction = "Save";
                        GrpWoBills.BringToFront();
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
                           
            //                if (TxtSVocherNo.Text == "")
            //                {

            //                    dt = BL.SelectCashReceipts("", "FromDt", "", TxtFrom.Text, TxtTo.Text, "", "");
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
            //                    dt = BL.SelectCashReceipts(TxtSVocherNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text, "", LocationCode);
            //                }
            //                GrdSCashReceipt.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdSCashReceipt.Rows.Add();
            //                        GrdSCashReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        GrdSCashReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSCashReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["ReceivedByName"].ToString();
            //                        GrdSCashReceipt.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
            //                        GrdSCashReceipt.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();


            //                        GrdSCashReceipt.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString(); ;
            //                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashReceipt.Rows[i].Cells[10].Value.ToString());
            //                        GrdSCashReceipt.Rows[i].Cells[7].Value = LocationName;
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
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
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
            //                    dt = BL.SelectCashReceipts("", "FromDt", "", TxtFrom.Text, TxtTo.Text, "", "");
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
            //                    dt = BL.SelectCashReceipts(TxtSVocherNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text, "", LocationCode);
            //                }
            //                GrdSCashReceipt.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdSCashReceipt.Rows.Add();
            //                        GrdSCashReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        GrdSCashReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSCashReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["ReceivedByName"].ToString();
            //                        GrdSCashReceipt.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
            //                        GrdSCashReceipt.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();


            //                        GrdSCashReceipt.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString(); ;
            //                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashReceipt.Rows[i].Cells[10].Value.ToString());
            //                        GrdSCashReceipt.Rows[i].Cells[7].Value = LocationName;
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

        private void TxtReceivedByCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Receby");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void TxtReceivedByCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Receby");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void TxtReceivedByCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Receby");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void GrdCashReceipts_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCashReceipts,0, 13);
                }
                
                
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCashReceipts.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString())
                            {
                                DtDataBills.Rows.Remove(DtDataBills.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    
                    SW.STRowDelete(GrdCashReceipts);
                }
                
                SW.SWRowHeaderNo(GrdCashReceipts);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashReceipts_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCashReceipts.CurrentCell.ColumnIndex == 0)
                {
                    LblGrdF1Help.Visible = true;
                }
                else
                {
                    LblGrdF1Help.Visible = false;
                }
                if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) == null)
                {
                    GrdCashReceipts.CurrentRow.Cells[0].ReadOnly = true;
                    GrdCashReceipts.CurrentRow.Cells[1].ReadOnly = true;
                    GrdCashReceipts.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdCashReceipts.CurrentRow.Cells[0].ReadOnly = false;
                    GrdCashReceipts.CurrentRow.Cells[1].ReadOnly = false;
                    GrdCashReceipts.CurrentRow.Cells[2].ReadOnly = false;
                }
                LblRowInsert.Visible = true;
                if (GrdCashReceipts.RowCount > 1)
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

        private void GrdCashReceipts_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            /*try
            {
                LblRowInsert.Visible = false;
                SubTotal();
                if (e.ColumnIndex == 2)
                {
                    
                    if (Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0.00)
                    {
                        string CostCenterApplicable = "";
                        CostCenterApplicable = SW.SWGet_Name("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value));
                        if (CostCenterApplicable == "YES")
                        {
                            if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0) // && GridBankReceipt.CurrentCell.ColumnIndex == 5)
                            {
                                GrdCostCentre.Visible = true;
                                grpCostCentre.BringToFront();

                                txtCostTotal.Text = GrdCashReceipts.CurrentRow.Cells[2].Value.ToString();
                                txtMainAccCode.Text = GrdCashReceipts.CurrentRow.Cells[0].Value.ToString();

                                int intCount = DtCostCenter.Rows.Count;
                                int intRow = 0;
                                if (intCount > 0)
                                {
                                    //int fnflg;
                                    //fnflg = 0;
                                    GrdCostCentre.Rows.Clear();
                                    for (int i = 0; i < intCount; i++)
                                    {
                                        if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GrdCashReceipts.CurrentRow.Index.ToString()))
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
                                    dt = BL.SelectBankReceipts(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "SelectCostCentre", "", "", "", "", "");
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
                        else if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0)// && GridBankReceipt.CurrentCell.ColumnIndex == 4)
                        {
                            String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value));

                            if (dtbillref == "YES")
                            {
                                GrdSupplierPayment.Visible = true;
                                GrpBill.Visible = true;
                                GrpBill.BringToFront();
                                TxtBillAmount.Text = GrdCashReceipts.CurrentRow.Cells[2].Value.ToString();
                                txtMainAccCode.Text = Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value);
                                GrdSupplierPayment.Focus();
                                
                                int intbillcount = 0;
                                if (DtDataBills.Rows.Count > 0)
                                {
                                    GrdSupplierPayment.Rows.Clear();
                                   
                                    for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                    {
                                        if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == Convert.ToString(txtMainAccCode.Text) ) & (DtDataBills.Rows[i]["RowNo"].ToString() == GrdCashReceipts.CurrentRow.Index.ToString()))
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
                                            }
                                        }
                                    }

                                     
                                   
                                    dt.Rows.Clear();
                                    dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim(), "PendingBills", TxtAccountYear.Text, txtMainAccCode.Text,TxtVocherDate.Text, DtDataBills);
                         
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
                                            GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = dt.Rows[i]["DueDays"].ToString();
                                            intbillcount = intbillcount + 1;
                                            LockColumn(intbillcount);
                                        }

                                         
                                    }



                                    CallSubTotal();
                                    CalculateDifference();
                                }
                                else
                                {
                                   // GrdSupplierPayment.Rows.Clear();
                                   
                                    dt.Rows.Clear();
                                    dt = BL.SelectBankReceipts(TxtVocherDate.Text, "InvoiceBal", "", "", "", txtMainAccCode.Text, "");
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
            }*/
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


        private void SubTotal()
        {
            try
            {
                Double _Amount, _GridAmount, _TotalAmt;
                _Amount = 0.00; _TotalAmt = 0.00;
                for (int i = 0; i < GrdCashReceipts.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdCashReceipts.Rows[i].Cells[2].Value);
                    GrdCashReceipts.Rows[i].Cells[2].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdCashReceipts.Rows[i].Cells[2].Value);
                    GrdCashReceipts.Rows[i].Cells[2].Value = _GridAmount;
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                TxtTotalAmount.Text = (_TotalAmt.ToString());
                TxtTotalAmount1.Text = (_TotalAmt.ToString());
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
                String Flg = "Cr";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVocherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCashReceipts_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCashReceipts.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void TxtReceivedByCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Lbls2, LblVoucherF1Help, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReceivedByCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblVoucherF1Help.Visible = false;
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
                TxtVocherDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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

        private void GrdCashReceipts_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCashReceipts);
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
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_CashReceiptHt", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text); 
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtVocherDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtVocherDate.Text = "";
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

        private void DTP2_Leave(object sender, EventArgs e)
        {
            ////try
            ////{
            ////    string strmaxdate = "";
            ////    strmaxdate = SW.SWGetMaxDate("Tbl_CashReceiptHt", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text);
            ////    if (Convert.ToDateTime(TxtVocherDate.Text) < Convert.ToDateTime(strmaxdate))
            ////    {
            ////        TxtVocherDate.Text = "";
            ////        MessageBox.Show("Invalid Date");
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

        private void FrmCashReceipts_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cash Receipts", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cash Receipts", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtCustomerCode_Leave(object sender, EventArgs e)
        {

        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (StrAction == "Save")
                        {
                            Callsearch("Cust");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
                            FrmV.ShowDialog(this);
                        }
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

        private void TxtCustomerCode_Enter(object sender, EventArgs e)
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

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Cust");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void SubTotalBill()
        {
            try
            {
                Double _InvoiceAmt, _InvoiceBal, _AmtReceived, _Balance, TotalReceivedAmount = 0.00, BankCharges = 0.00;

                _InvoiceAmt = 0; _AmtReceived = 0; _Balance = 0;

                double CrAmt = 0.0;

                for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                {
                    _InvoiceAmt = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[2].Value);
                    _InvoiceBal = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[3].Value);
                    _AmtReceived = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value);
                    CrAmt = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value);
                    BankCharges = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[7].Value);
                    if (Math.Round((_AmtReceived), 2) > _InvoiceBal)
                    {
                        MessageBox.Show("Received Amount should not be greater then Balance Amount:" + _InvoiceBal, CompanyName);
                        GrdSupplierPayment.Rows[i].Cells[4].Value = 0.00;
                        _AmtReceived = 0.00;
                    }
                    TxtTotalAmount1.Text = Math.Round(TotalReceivedAmount, 2).ToString();
                    _Balance = Convert.ToDouble(Math.Round(_InvoiceBal, 2) - (Math.Round(_AmtReceived, 2) + Math.Round(BankCharges, 2) + Math.Round(CrAmt, 2)));
                    GrdSupplierPayment.Rows[i].Cells[8].Value = Convert.ToDouble(_Balance);
                    TotalReceivedAmount = TotalReceivedAmount + (_AmtReceived + BankCharges + CrAmt);
                }

                TxtTotalAmount1.Text = Math.Round(TotalReceivedAmount, 2).ToString();

               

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
                    //GrpAcc.Visible = true;
                    GrpCheque.Visible = false;
                    // TxtAccountCode.Tag = "S Account Code";
                    TxtBankCode.Tag = "";
                }
                else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "Advance(Cheque)")
                {
                    
                    GrpAcc.Visible = false;
                }
                else if (CmbReceiptType.Text == "NEFT")
                {
                    LblDDChequeNo.Visible = false;
                    TxtDDChequeNo.Visible = false;
                    TxtDDChequeNo.Tag = "";
                    TxtAccountCode.Tag = "";
                    TxtBankCode.Tag = "S Bank Code";
                    LblNEFT.Visible = true;
                    TxtNEFTNo.Visible = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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



        private void GrdCustomerReceipt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            
        }

        private void GrdCustomerReceipt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtLocationName, LblVoucherF1Help, 0);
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblVoucherF1Help.Visible = false;
                }
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {

                        DataTable SelectDtData = new DataTable();
                        SelectDtData = BL.SelectCashReceipts("", "FillCostCentre", "", "", "", "", TxtLocationCode.Text);
                        GrdCostCentre.Rows.Clear();
                        for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        {
                            GrdCostCentre.Rows.Add();
                            GrdCostCentre.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["CostCenterCode"].ToString();
                            GrdCostCentre.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["CostCenterName"].ToString();
                        }
                        SubTotalBill();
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

        private void GrdCashReceipts_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            #region Old Code

                    //try
                    //{
                    //    if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0 && GrdCashReceipts.CurrentCell.ColumnIndex == 4)
                    //    {
                    //        GrdSupplierPayment.Visible = true;
                    //        GrpBill.Visible = true;
                    //        GrpBill.BringToFront();
                    //        TxtBillAmount.Text = TxtTotalAmount.Text;
                    //        int intbillcount = 0;
                    //        if (DtDataBills.Rows.Count > 0)
                    //        {
                    //            GrdSupplierPayment.Rows.Clear();

                    //            for (int i = 0; i < DtDataBills.Rows.Count; i++)
                    //            {
                    //                if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GrdCashReceipts.CurrentRow.Index.ToString()))
                    //                {
                    //                    GrdSupplierPayment.Rows.Add();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[0].Value = DtDataBills.Rows[i]["AgainstRef"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[1].Value = DtDataBills.Rows[i]["invoiceNo"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[2].Value = Convert.ToDateTime(DtDataBills.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = DtDataBills.Rows[i]["InvoiceAmount"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[4].Value = DtDataBills.Rows[i]["BalanceAmount"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[5].Value = Convert.ToInt16(DtDataBills.Rows[i]["CheckSelect"].ToString());
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[6].Value = DtDataBills.Rows[i]["AmountReceived"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[8].Value = DtDataBills.Rows[i]["Balance"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[9].Value = DtDataBills.Rows[i]["CrDr"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[10].Value = DtDataBills.Rows[i]["VoucherNo2"].ToString();
                    //                    GrdSupplierPayment.Rows[intbillcount].Cells[1].ReadOnly = true;
                    //                    intbillcount = intbillcount + 1;
                    //                }
                    //            }
                    //            DtDataBills.Rows.Clear();
                    //        }
                    //        else
                    //        {
                    //            GrdSupplierPayment.Rows.Clear();
                    //            dt.Rows.Clear();
                    //            dt = BL.SelectCashReceipts("", "InvoiceBal", "", "", "", GrdCashReceipts.CurrentRow.Cells[0].Value.ToString(), "");
                    //            if (dt.Rows.Count > 0)
                    //            {
                    //                for (int i = 0; i < dt.Rows.Count; i++)
                    //                {
                    //                    GrdSupplierPayment.Rows.Add();
                    //                    GrdSupplierPayment.Rows[i].Cells[0].Value = "Against Ref.";
                    //                    GrdSupplierPayment.Rows[i].Cells[1].Value = dt.Rows[i]["InvoiceNo"].ToString();
                    //                    GrdSupplierPayment.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                    //                    GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["InvoiceAmount"].ToString();
                    //                    GrdSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["Balance"].ToString();
                    //                    GrdSupplierPayment.Rows[i].Cells[9].Value = dt.Rows[i]["CrDr"].ToString(); 
                    //                }
                    //            }
                    //        }
                    //    }
                    //    else if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0 && GrdCashReceipts.CurrentCell.ColumnIndex == 5)
                    //    {
                    //        GrdCostCentre.Visible = true;
                    //        grpCostCentre.BringToFront();

                    //        txtCostCenterAmount.Text = TxtTotalAmount.Text;
                    //        int intCount = DtCostCenter.Rows.Count;
                    //        int intRow = 0;
                    //        if (intCount > 0)
                    //        {
                    //           // int fnFlg = 0;
                    //            GrdCostCentre.Rows.Clear();
                    //            for (int i = 0; i < intCount; i++)
                    //            {
                    //                if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GrdCashReceipts.CurrentRow.Index.ToString()))
                    //                {
                    //                    GrdCostCentre.Rows.Add();
                    //                    GrdCostCentre.Rows[i].Cells[0].Value = DtCostCenter.Rows[i]["LocationCode"].ToString();
                    //                    GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCostCenter.Rows[i]["LocationCode"].ToString());
                    //                    GrdCostCentre.Rows[i].Cells[2].Value = DtCostCenter.Rows[i]["CostCenterCode"].ToString();
                    //                    GrdCostCentre.Rows[i].Cells[3].Value = DtCostCenter.Rows[i]["CostCenterName"].ToString();
                    //                    GrdCostCentre.Rows[i].Cells[4].Value = DtCostCenter.Rows[i]["Amount"].ToString();
                    //                    intRow++;
                    //                   // fnFlg = 1;
                    //                }
                    //                else
                    //                {
                    //                    dt = BL.SelectCashReceipts("","FillCostCentre", "", "", "", "", TxtLocationCode.Text);
                    //                    GrdCostCentre.Rows.Clear();
                    //                    if (dt.Rows.Count > 0)
                    //                    {
                    //                        for (int j = 0; j < dt.Rows.Count; j++)
                    //                        {
                    //                            GrdCostCentre.Rows.Add();
                    //                            GrdCostCentre.Rows[j].Cells[0].Value = dt.Rows[j]["LocationCode"].ToString();
                    //                            GrdCostCentre.Rows[j].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[j]["LocationCode"].ToString());
                    //                            GrdCostCentre.Rows[j].Cells[2].Value = dt.Rows[j]["CostCenterCode"].ToString();
                    //                            GrdCostCentre.Rows[j].Cells[3].Value = dt.Rows[j]["CostCenterName"].ToString();
                    //                            GrdCostCentre.Rows[j].Cells[4].Value = "0.00";

                    //                        }
                    //                    }
                    //                }

                    //            }
                    //            DtCostCenter.Rows.Clear();
                    //        }
                    //        else
                    //        {
                    //            GrdCostCentre.Rows.Clear();
                    //            dt = BL.SelectCashReceipts(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "SelectCostCentre", "", "", "", "", "");
                    //            if (dt.Rows.Count > 0)
                    //            {
                    //                for (int i = 0; i < dt.Rows.Count; i++)
                    //                {
                    //                    GrdCostCentre.Rows.Add();
                    //                    GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                    //                    GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    //                    GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                    //                    GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                    //                    GrdCostCentre.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();
                    //                }

                    //                //SubTotalBillWise();
                    //            }
                    //            else
                    //            {
                    //                dt = BL.SelectCashReceipts("", "FillCostCentre", "", "", "", "", TxtLocationCode.Text);
                    //                GrdCostCentre.Rows.Clear();
                    //                if (dt.Rows.Count > 0)
                    //                {
                    //                    for (int i = 0; i < dt.Rows.Count; i++)
                    //                    {
                    //                        GrdCostCentre.Rows.Add();
                    //                        GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                    //                        GrdCostCentre.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    //                        GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                    //                        GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                    //                        GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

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

                if (Convert.ToDouble(txtCostTotal.Text) == Amount)
                {
                    int intCount = DtCostCenter.Rows.Count;
                    intCount = GrdCostCentre.Rows.Count;
                    intCount = DtCostCenter.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtCostCenter.Rows[intCount - 1][1].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString())
                            {
                                DtCostCenter.Rows.Remove(DtCostCenter.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    intCount = GrdCostCentre.Rows.Count;
                    DataRow drRow;
                    DtCostCenter.Rows.Clear();
                    for (int i = 0; i < intCount - 1; i++)
                    {
                        if (GrdCostCentre.Rows[i].Cells[0].Value.ToString() != "")
                        {
                            drRow = DtCostCenter.NewRow();
                            drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text;
                            drRow["AccCode"] = GrdCashReceipts.CurrentRow.Cells[0].Value.ToString();
                            drRow["LocationCode"] = GrdCostCentre.Rows[i].Cells[0].Value.ToString();
                            drRow["CostCenterCode"] = GrdCostCentre.Rows[i].Cells[2].Value.ToString();
                            drRow["CostCenterName"] = GrdCostCentre.Rows[i].Cells[3].Value.ToString();
                            drRow["Amount"] = GrdCostCentre.Rows[i].Cells[4].Value.ToString();
                            drRow["RowNo"] = GrdCashReceipts.CurrentRow.Index.ToString();
                            drRow["SlNo"] = i + 1;

                            DtCostCenter.Rows.Add(drRow);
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
                GrpButtons.Visible = true;
                Grphead.Visible = true;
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

        private void BtnBillOk_Click(object sender, EventArgs e)
        {
            try
            {
                
                if (string.IsNullOrEmpty(Convert.ToString(txtMainAccCode.Text)))
                {
                    MessageBox.Show("Check Account Code Main Grid",SW.strCompanyName);
                    return;
                }
                
                
                
                if (Convert.ToDouble(TxtBillAmount.Text) == Convert.ToDouble(TxtGrdBillTotal.Text))
                {
                    int intCount = DtDataBills.Rows.Count;
                    intCount = GrdSupplierPayment.Rows.Count;

                    intCount = DtDataBills.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                           // if (DtDataBills.Rows[intCount - 1][1].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString())
                            if (DtDataBills.Rows[intCount - 1][1].ToString() == Convert.ToString(txtMainAccCode.Text))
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
                            DRowBill["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text;
                            DRowBill["AccCode"] = Convert.ToString(txtMainAccCode.Text);
                            DRowBill["AgainstRef"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value);
                            DRowBill["InvoiceNo"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value);
                            DRowBill["InvoiceDate"] = Convert.ToDateTime(GrdSupplierPayment.Rows[i].Cells[2].Value).ToString("dd/MM/yyyy");
                            DRowBill["InvoiceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[3].Value);
                            DRowBill["BalanceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[4].Value);
                            DRowBill["CheckSelect"] = Convert.ToInt16(GrdSupplierPayment.Rows[i].Cells[5].Value);
                     
                            if(string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[i].Cells[6].Value)))
                            {
                                DRowBill["AmountReceived"] =0.00;
                            }
                            else
                            {
                                DRowBill["AmountReceived"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[6].Value);
                            }
                        
                            DRowBill["Balance"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[8].Value);

                            DRowBill["CrDr"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[9].Value);
                            DRowBill["VoucherNo2"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[10].Value);
                            DRowBill["DueDays"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[11].Value);
                            DRowBill["LocationCode"] =Convert.ToString( TxtLocationCode.Text);
                            DRowBill["RowNo"] = GrdCashReceipts.CurrentRow.Index.ToString();
                            DRowBill["SlNo"] = Convert.ToInt32(i + 1);
                            DtDataBills.Rows.Add(DRowBill);
   
                            DtAllocateBills = DtDataBills;
                        }
                    }
                    SubTotal();
                    GrpBill.SendToBack();
                    GrpWoBills.BringToFront();
                    GrdCashReceipts.Focus();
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
                Grphead.Visible = true;
                grpCostCentre.Visible = true;
                GrdSupplierPayment.Visible = true;
                GrpBill.SendToBack();
                grpCostCentre.SendToBack();
                GrpWoBills.Visible = true;
                GrpWoBills.BringToFront();
                GrdCashReceipts.Focus();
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

        private void GrdCostCentre_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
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
                txtCostTotal.Text = (_TotalAmt.ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCentre_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdCostCentre);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustomerReceipt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblBillDel.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCentre_Leave(object sender, EventArgs e)
        {
            try
            {
                LblCostDel.Visible = false;
                Double _GridAmount, _TotalAmt;
                _TotalAmt = 0;
                for (int i = 0; i < GrdCostCentre.RowCount - 1; i++)
                {
                    _GridAmount = Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value);
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                txtCostTotal.Text = (_TotalAmt.ToString());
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
                    //if (SelectVal == 1)
                    //{
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                    //}

                    ////else
                    ////{
                    ////    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    ////}


                    //if (TxtBillAmount.Text == "") TxtBillAmount.Text = "0.00";
                    //if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";

                    //if ((Convert.ToDouble(TxtGrdBillTotal.Text) > Convert.ToDouble(TxtBillAmount.Text)))
                    //{
                    //    MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                    //    return;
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Credit";
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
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

                TxtTotCredit.Text = Math.Round(CrTotal,2).ToString();
                TxtDebit.Text = Math.Round((dblTotal + NewReffTotal),2).ToString();
                TxtDiffCrDr.Text = Math.Round((Convert.ToDouble(TxtDebit.Text)- Convert.ToDouble(TxtTotCredit.Text)),2).ToString();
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
            double dblTotal = 0.00;
            double CrTotal = 0.00;
            double NewReffTotal = 0;
            
            try
            {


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

                        }
                         
                    }
                }

                #region Old Code
                //if (dblTotal >= CrTotal)
                //{
                //    TxtGrdBillTotal.Text = (dblTotal - CrTotal).ToString();
                //}
                //else
                //{
                //    TxtGrdBillTotal.Text = (CrTotal - dblTotal).ToString();
                //}
                #endregion

                TxtGrdBillTotal.Text = Math.Round(((dblTotal - CrTotal)+NewReffTotal),2).ToString();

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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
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

                string RefType = Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[0].Value);
                if (RefType == "New Ref.")
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].Value = "Credit";
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[9].ReadOnly = true;
                }


                if (GrdSupplierPayment.CurrentCell.ColumnIndex == 5)
                {
                    //int SelectVal = 0;
                    //SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[5].Value);
                    //if (SelectVal == 1)
                    //{
                    //    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value));
                    //}


                    //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;

                    //CallSubTotal();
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

        private void GrdSupplierPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            


                if (e.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                    }
                    //else
                    //{
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    //    GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = "0.00";
                    //}
                }


                if (e.ColumnIndex == 5)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(TxtBillAmount.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;


                    //if (TxtBillAmount.Text == "") TxtBillAmount.Text = "0.00";
                    //if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";


                    //if (Convert.ToDouble(TxtBillAmount.Text) < Convert.ToDouble(TxtGrdBillTotal.Text))
                    //{
                    //    MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                    //    return;
                    //}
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
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].Value = "Credit";
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;
            }
            else
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[9].ReadOnly = true;
            }

            
                if (e.ColumnIndex == 1)
                {
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", GrdCashReceipts.CurrentRow.Cells[0].Value.ToString(), "", GrdSupplierPayment.CurrentRow.Cells[1].Value.ToString());
                    if (Dt.Rows.Count > 0)
                    {
                        MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                        GrdSupplierPayment.CurrentRow.Cells[1].Value = "";
                    }

                }
            

        }

   private void GrdCashReceipts_CellEndEdit(object sender, DataGridViewCellEventArgs e)
            
    {
            if (e.ColumnIndex == 2)
            {
                string CostCenterApplicable = "";
                CostCenterApplicable = SW.SWGet_Name("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value));
                if (CostCenterApplicable == "YES")
                {
                    if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0) // && GridBankReceipt.CurrentCell.ColumnIndex == 5)
                    {
                        GrdCostCentre.Visible = true;
                        grpCostCentre.BringToFront();

                        txtCostTotal.Text = GrdCashReceipts.CurrentRow.Cells[2].Value.ToString();
                        txtMainAccCode.Text = GrdCashReceipts.CurrentRow.Cells[0].Value.ToString();

                        int intCount = DtCostCenter.Rows.Count;
                        int intRow = 0;
                        if (intCount > 0)
                        {
                            //int fnflg;
                            //fnflg = 0;
                            GrdCostCentre.Rows.Clear();
                            for (int i = 0; i < intCount; i++)
                            {
                                if ((DtCostCenter.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtCostCenter.Rows[i]["AccCode"].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString()) & (DtCostCenter.Rows[i]["RowNo"].ToString() == GrdCashReceipts.CurrentRow.Index.ToString()))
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
                                    dt = BL.SelectBankReceipts("", "FillCostCentre", MdlAuto.StrAccYear, "", "", GrdCashReceipts.CurrentRow.Cells[0].Value.ToString(), TxtLocationCode.Text);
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
                            dt = BL.SelectBankReceipts(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text, "SelectCostCentre", "", "", "", "", "");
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
                                dt = BL.SelectBankReceipts("", "FillCostCentre", "", "", "", GrdCashReceipts.CurrentRow.Cells[0].Value.ToString(), TxtLocationCode.Text);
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
                else if (Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdCashReceipts.CurrentRow.Cells[2].Value) > 0) 
                {
                    String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GrdCashReceipts.CurrentRow.Cells[0].Value));

                    if (dtbillref == "YES")
                    {
                        GrdSupplierPayment.Visible = true;
                        GrpBill.Visible = true;
                        GrpBill.BringToFront();
                        TxtBillAmount.Text = GrdCashReceipts.CurrentRow.Cells[2].Value.ToString();
                        txtMainAccCode.Text = GrdCashReceipts.CurrentRow.Cells[0].Value.ToString();
                        SohwLedgerValue(GrdCashReceipts.CurrentRow.Cells[0].Value.ToString());
                        GrdSupplierPayment.Focus();
                        int intbillcount = 0;
                        if (DtDataBills.Rows.Count > 0)
                        {
                            GrdSupplierPayment.Rows.Clear();
                           
                            for (int i = 0; i < DtDataBills.Rows.Count; i++)
                            {
                                if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GrdCashReceipts.CurrentRow.Cells[0].Value.ToString()) & (DtDataBills.Rows[i]["RowNo"].ToString() == GrdCashReceipts.CurrentRow.Index.ToString()))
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
                            
                            
                            dt.Rows.Clear();
                            dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVocherNo.Text.Trim(), "PendingBills", TxtAccountYear.Text, txtMainAccCode.Text, TxtVocherDate.Text, DtDataBills);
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
                                    GrdSupplierPayment.Rows[intbillcount].Cells[3].Value = dt.Rows[i]["BalAmt"].ToString();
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
                            
                            dt.Rows.Clear();
                            dt = BL.SelectBankReceipts(TxtVocherDate.Text, "InvoiceBal", MdlAuto.StrAccYear, "", "", GrdCashReceipts.CurrentRow.Cells[0].Value.ToString(), "");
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

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Loct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void txtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text == "Press F1 For Help")
            {
                txtSLocationCode.Text = "";
                txtSLocationCode.ForeColor = Color.Black;
            }
        }

        private void txtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text.Length == 0)
            {
                txtSLocationCode.Text = "Press F1 For Help";
                txtSLocationCode.ForeColor = Color.LightGray;
            }
        }

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Loct");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                    txtSLocationCode.Clear();
                    txtSlocationName.Clear();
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

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Loct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtSlocationName.Clear();
                    txtSLocationCode.Clear();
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

        private void txtSAccountName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AccountName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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

        private void txtSAccountName_TextChanged(object sender, EventArgs e)
        {




        }

        private void txtSAccountName_Enter(object sender, EventArgs e)
        {
            if (txtSAccountName.Text == "Press F1 For Help")
            {
                txtSAccountName.Text = "";
                txtSAccountName.ForeColor = Color.Black;
            }
        }

        private void txtSAccountName_Leave(object sender, EventArgs e)
        {
            if (txtSAccountName.Text.Length == 0)
            {
                txtSAccountName.Text = "Press F1 For Help";
                txtSAccountName.ForeColor = Color.LightGray;
            }
        }

        private void txtSAccountName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AccountName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                  
                    TxtSAccountCode.Clear();
                    txtSAccountName.Clear();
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

        private void txtSAccountName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("AccountName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashReceipts");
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
                    TxtSAccountCode.Clear();
                    txtSAccountName.Clear();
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
        private void Sfill()
        {
            try
            {

               // String LocationCode = Convert.ToString(GrdSCashReceipt.CurrentRow.Cells[10].Value);
                dt = BL.SelectCashReceipts(TxtSVocherNo.Text, "BtnProcess", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtSAccountCode.Text, txtSLocationCode.Text);
                GrdSCashReceipt.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCashReceipt.Rows.Add();
                        GrdSCashReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCashReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["ReceivedByName"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[5].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdSCashReceipt.Rows[i].Cells[6].Value = dt.Rows[i]["TotalAmount"].ToString();


                        GrdSCashReceipt.Rows[i].Cells[10].Value = dt.Rows[i]["LocationCode"].ToString(); ;
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdSCashReceipt.Rows[i].Cells[10].Value.ToString());
                        GrdSCashReceipt.Rows[i].Cells[7].Value = LocationName;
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

        private void Emp()
        {
            if (txtSLocationCode.Text == "Press F1 For Help")
            {
                txtSLocationCode.Text = "";
            }
            if (TxtSVocherNo.Text == "Press F1 For Help")
            {
                TxtSVocherNo.Text = "";
            }
            

        }

        private void Emp1()
        {
            if (txtSLocationCode.Text == "")
            {
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Help";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            }
            if (TxtSVocherNo.Text == "")
            {
                TxtSVocherNo.ForeColor = Color.Gray;
                TxtSVocherNo.Text = "Press F1 For Help";
                this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

            }
            

        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            Sfill();
            Emp1();
        }

        private void TxtReceivedByName_TextChanged(object sender, EventArgs e)
        {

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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillAmount.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;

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
                        if (TxtBillAmount.Text == "") TxtBillAmount.Text = "0.00";
                        if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";

                        if ((Convert.ToDouble(TxtGrdBillTotal.Text) > Convert.ToDouble(TxtBillAmount.Text)))
                        {
                            MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                            return;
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

        private void TxtVocherDate_TextChanged(object sender, EventArgs e)
        {
        }

        private void GrdSupplierPayment_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            

                if (e.ColumnIndex == 5)
                {
                    GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(TxtBillAmount.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;

                }

                if (e.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdSupplierPayment.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value));
                    }

                    CallSubTotal();
                    CalculateDifference();
                    if (TxtBillAmount.Text == "") TxtBillAmount.Text = "0.00";
                    if (TxtGrdBillTotal.Text == "") TxtGrdBillTotal.Text = "0.00";

                    if ((Convert.ToDouble(TxtGrdBillTotal.Text) > Convert.ToDouble(TxtBillAmount.Text)))
                    {
                        MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                        return;
                    }


                }


                

        }

        private void GrdSupplierPayment_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(TxtBillAmount.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
                CallSubTotal();
                CalculateDifference();
            }
        }

        private void GrdSupplierPayment_CellMouseUp(object sender, DataGridViewCellMouseEventArgs e)
        {

                //if (e.ColumnIndex == 5)
                //{
                //   CallSubTotal();
                //}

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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillAmount.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    }
                }


                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(TxtBillAmount.Text), Convert.ToDouble(TxtGrdBillTotal.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                }


                CallSubTotal();
                CalculateDifference();
            }

        }

        private void TxtVocherDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbReceiptType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Cash Receipt");
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP2.Enabled = false;
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_CashReceiptHt", "VoucherNo", VoucherNo);
            TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "Locationcode", TxtLocationCode.Text);
            string Cash = VoucherNo;
            TxtVocherNo.Text = Cash.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            DisplayHeaderTable(VoucherNo, "SelectHd");
            DisplayDtTable(VoucherNo, "SelectDt");
            DisplayBillTable(VoucherNo, "SelectDtBills");
            DisplayCostCentre(VoucherNo, "SelectCostCentre");
            TxtLocationCode.Focus();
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

        private void txtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "CashReceiptLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    txtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GrdCashReceipts.Rows[0].Cells[0].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdCashReceipts.Rows[0].Cells[0].Value)))
                    {
                        string Acccode = Convert.ToString(GrdCashReceipts.Rows[0].Cells[0].Value);
                        Dt = BL.SelectNarration("", "CashReceiptLastLedger", Acccode);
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

        private void GrdCashReceipts_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {

        }

    }
}
