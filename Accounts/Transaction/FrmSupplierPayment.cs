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
    public partial class FrmSupplierPayment : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        Double TotPaidAmount = 0.00, TotTDS = 0.00;
        int IntIncNo;
        bool ChkFlag = true;       
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        string FlagG = "SP";
        String CrEntryCode = "", BankCurrencyCode = "";

        public FrmSupplierPayment()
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
                FlagG = "SP";
                txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMMdd");
                IntIncNo = SW.SWGetMaxCode1("Tbl_SupplierPaymentHt", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                TxtPaymentNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                TxtPaymentDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
        private void CodeGennew()
        {
            try
            {
                FlagG = "SP";
                txtCodeGen.Text = Convert.ToDateTime(TxtPaymentDate.Text).ToString("yyMMdd");
                IntIncNo = SW.SWGetMaxCode1("Tbl_SupplierPaymentHt", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtPaymentDate.Text).ToString("yyMM"));
                TxtPaymentNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                //TxtPaymentDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                SubTotal();
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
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
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = txtCodeGen.Text + TxtPaymentNo.Text;// +'/' + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("PaymentNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("AmountPaid", typeof(string)));
                DtData.Columns.Add(new DataColumn("TDS", typeof(string)));
                DtData.Columns.Add(new DataColumn("Balance", typeof(string)));
                DtData.Columns.Add(new DataColumn("CheckSelect", typeof(string)));
                DtData.Columns.Add(new DataColumn("CheckDbFlag", typeof(string)));
                DtData.Columns.Add(new DataColumn("DbAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Reason", typeof(string)));
                DtData.Columns.Add(new DataColumn("Division", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value) > 0)
                    {
                        DRow = DtData.NewRow();
                        DRow["PaymentNo"] = Convert.ToString(com);
                        DRow["BillNo"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[0].Value);
                        DRow["BillDate"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[1].Value);
                        DRow["BillAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[2].Value);
                        DRow["BalanceAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[3].Value);
                        DRow["AmountPaid"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[4].Value);
                        DRow["TDS"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[5].Value);
                        DRow["Balance"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[6].Value);
                        if (Convert.ToBoolean(GrdSupplierPayment.Rows[i].Cells[7].Value) == true)
                        {
                            DRow["CheckSelect"] = "1";
                        }
                        else
                        {
                            DRow["CheckSelect"] = "0";
                        }
                        if (Convert.ToBoolean(GrdSupplierPayment.Rows[i].Cells[9].Value) == true)
                        {
                            DRow["CheckDbFlag"] = "1";
                        }
                        else
                        {
                            DRow["CheckDbFlag"] = "0";
                        }
                        DRow["DbAmount"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[10].Value);
                        DRow["Reason"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[11].Value);
                        DRow["Division"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[12].Value);
                        DRow["VoucherNo"] = Convert.ToString(GrdSupplierPayment.Rows[i].Cells[13].Value);
                        DRow["SlNo"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                DtAllocate1 = DtData1;
                String Cancel, AccPayee;
                if (Convert.ToString(CheckCancel.Checked) == "True")
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }
                if (Convert.ToString(ChkAccPayee.Checked) == "True")
                {
                    AccPayee = "1";
                }
                else
                {
                    AccPayee = "0";
                }
                String Cancel1 = "";
                if (ChkCancel.Checked == true)
                {
                    Cancel1 = "1";
                }
                else
                {
                    Cancel1 = "0";
                }
                if (TxtConvertionValue.Text == "") TxtConvertionValue.Text = "0.00";
                if (TxtConvertionAmount.Text == "") TxtConvertionAmount.Text = "0.00";

                string ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtAccountCode.Text);
                String TotPaidAmountC = "0.00", TotTDSC = "0.00";
                if (ByAccountCurrencyCode == "INR")
                {
                    TotPaidAmountC = "0.00";
                    TotTDSC = "0.00";
                }
                else
                {
                    if (TotPaidAmount != 0)
                    {
                        TotPaidAmountC = (Math.Round((TotPaidAmount / Convert.ToDouble(TxtConvertionValue.Text)), 2)).ToString();
                    }
                    else
                    {
                        TotPaidAmountC = "0.00";
                    }
                    if (TotTDS != 0)
                    {
                        TotTDSC = (Math.Round((TotTDS / Convert.ToDouble(TxtConvertionValue.Text)), 2)).ToString();
                    }
                    else
                    {
                        TotTDSC = "0.00";
                    }
                }

                dt = BL.SupplierPayment(com.ToString(), TxtPaymentDate.Text, TxtAccountYear.Text, CmbPartyType.Text, TxtSupplierCode.Text, TxtSupplierName.Text, CmbPaymentType.Text,
                TxtTotalAmount.Text, Cancel, TxtAmountInWords.Text, TxtAccountCode.Text, TxtAccountName.Text, TxtDDChequeNo.Text, TxtBankCode.Text, TxtBankName.Text, TxtTotalAmount1.Text,
                TxtNaration.Text, TxtPaymentNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
                txtCodeGen.Text, FlagG, txtPayeeName.Text, AccPayee, Cancel1, TxtCancelReason.Text, TxtConvertionValue.Text, TxtConvertionAmount.Text);
                if (ChkCancel.Checked == false)
                {
                    if (CmbPaymentType.Text != "Advance Adjustment")
                    {
                        //for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                        //{
                        dt = BL.GACTransaction(com.ToString(), TxtPaymentDate.Text, TxtSupplierCode.Text, TxtAccountCode.Text, TotPaidAmount.ToString(), TxtAccountCode.Text, TxtDDChequeNo.Text, TxtNaration.Text, "GSP", "", TxtAccountYear.Text, "", TxtPaymentDate.Text, "0", "", "", "0", FlagType, TotPaidAmountC);
                        if (TotTDS > 0)
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtPaymentDate.Text, CrEntryCode, TxtBankCode.Text, TotTDS.ToString(), TxtAccountCode.Text, TxtDDChequeNo.Text, TxtNaration.Text, "GSP", "", TxtAccountYear.Text, "", TxtPaymentDate.Text, "0", "", "", "0", FlagType, TotTDSC);
                        }
                        //}
                    }
                }
                else
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GSP", "Delete");
                }


                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        SW.PrintRpt("SupplierPayment.rpt", "Tbl_SupplierPaymentHt", "PaymentNo", txtCodeGen.Text + TxtPaymentNo.Text);
                    }
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    TxtTotalAmount.Text = "";
                    GrdSupplierPayment.Rows.Clear();
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP2.Enabled = true;
                    CodeGen();
                    //TxtSupplierCode.Focus();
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

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GSP";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtPaymentNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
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
                if (CmbPaymentType.Text != "Advance(Cash)" && CmbPaymentType.Text != "Advance(Cheque)")
                {
                    GrdSupplierPayment.Tag = "SSNNOOOOOOOOOO";
                }
                else
                {
                    GrdSupplierPayment.Tag = "SOOONOOOOOOOOO";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSupplierPayment))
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
                    GrdSupplierPayment.Rows.Clear();
                    StrAction = "Save";
                    DTP2.Enabled = true;
                    CodeGen();
                    CmbPaymentType.Focus();
                    BtnUpdatePayee.Visible = false;
                }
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
                    case "Cust":
                        TxtSupplierCode.Text = FrmView.listvar;
                        TxtSupplierName.Text = FrmView.ListSubVar;
                        break;
                    case "Payment":
                        TxtSPaymentNo.Text = FrmView.listvar;
                        break;
                    case "Supplier":
                        TxtSupplierCode.Text = FrmView.listvar;
                        TxtSupplierName.Text = FrmView.ListSubVar;
                        txtPayeeName.Text = FrmView.ListSubVar;

                        if (CmbPaymentType.Text == "Advance Adjustment")
                        {
                            TxtTotalAmount.Text = SW.SWGet_Name("Balance", "ViwSupplierPaymentAdvance", "SupplierCode", TxtSupplierCode.Text);
                            if (TxtTotalAmount.Text == "")
                            {
                                TxtTotalAmount.Text = "0";
                            }
                            if (Convert.ToDouble(TxtTotalAmount.Text) == 0)
                            {
                                MessageBox.Show("No Advance Pending", CompanyName);
                                TxtSupplierCode.Clear();
                                TxtSupplierName.Clear();
                                return;
                            }
                        }

                        if (CmbPaymentType.Text != "Advance(Cash)" && CmbPaymentType.Text != "Advance(Cheque)")
                        {
                            GrdSupplierPayment.Rows.Clear();
                            dt = BL.SelectSupplierPayment(TxtSupplierCode.Text, "ShwRec", "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSupplierPayment.Rows.Add();
                                    GrdSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSupplierPayment.Rows[i].Cells[2].Value = dt.Rows[i]["BillAmount"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["BalAmt"].ToString();
                                    GrdSupplierPayment.Rows[i].Cells[13].Value = dt.Rows[i]["VoucherNo"].ToString();
                                }
                            }
                        }
                        else
                        {
                            GrdSupplierPayment.Rows.Clear();
                            GrdSupplierPayment.Rows.Add();
                            GrdSupplierPayment.Rows[0].Cells[0].Value = "Advance";
                            GrdSupplierPayment.Rows[0].Cells[1].Value = "";
                            GrdSupplierPayment.Rows[0].Cells[2].Value = "0.00";
                            GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                            GrdSupplierPayment.Rows[0].Cells[13].Value = "";
                        }
                        break;

                    case "Bank":
                        if (CmbPaymentType.Text == "Cash" || CmbPaymentType.Text == "Advance(Cash)")
                        {
                            TxtAccountCode.Text = FrmView.listvar;
                            TxtAccountName.Text = FrmView.ListSubVar;
                        }
                        else if (CmbPaymentType.Text == "Cheque" || CmbPaymentType.Text == "Advance(Cheque)")
                        {
                            TxtBankCode.Text = FrmView.listvar;
                            TxtBankName.Text = FrmView.ListSubVar;
                            TxtAccountCode.Text = FrmView.listvar;
                            TxtAccountName.Text = FrmView.ListSubVar;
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

        private void FrmCustReceipt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSSupplierPayment);
                SW.SWGridColor(GrdSupplierPayment);
                SW.SWGridColor(GrdCustRecptInn);
                SW.SWRowHeaderNo(GrdSSupplierPayment);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP2.Enabled = true;
                CodeGen();
                FillGrid();
                CmbPaymentType.Focus();
           }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustReceipt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmCustReceipt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbPaymentType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Supplier":
                        if (CmbPaymentType.Text == "Advance Adjustment")
                        {
                            SW.SWComSearch("select distinct SupplierCode,PartyName from ViwSupplierPaymentAdvance A,Tbl_VendorHt B Where A.SupplierCode=B.PartyCode And B.PartyType='" + CmbPartyType.Text + "'", "Supplier", "A.SupplierCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbPaymentType.Text != "Advance(Cash)" && CmbPaymentType.Text != "Advance(Cheque)")
                        {
                            SW.SWComSearch("select distinct PartyCode,PartyName from viwBillDetails where PartyType='" + CmbPartyType.Text + "' And BalAmt>0", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select A.PartyCode,A.PartyName from Tbl_VendorHt A,Tbl_Account B Where B.AccYear ='" + MdlAuto.StrAccYear + "' and  A.PartyCode=B.AccCode and A.PartyType='" + CmbPartyType.Text + "'", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Payment":
                        SW.SWComSearch("select distinct PaymentNo,PaymentDate,SupplierCode,SupplierName,TotalAmount from Tbl_SupplierPaymentHt where AccountYear='" + MdlAuto.StrAccYear + "' ", "Payment", "PaymentNo", "PaymentDate", this, "where", "Receipt No", "Receipt Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "TotalAmount", "Total Amount", "", "", "", "", "", 0, "");
                        break;
                    case "Supp":
                        if (CmbPaymentType.Text == "Advance(Cheque)" || CmbPaymentType.Text == "Advance(Cash)")
                        {
                            if (CmbPartyType.Text == "Supplier")
                            {
                                SW.SWComSearch("select A.PartyCode,A.PartyName from Tbl_VendorHt A,Tbl_Account B Where A.PartyCode=B.AccCode and A.PartyType='Supplier'", "Supp", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbPartyType.Text == "Subcontractor")
                            {
                                SW.SWComSearch("select A.PartyCode,A.PartyName from Tbl_VendorHt A,Tbl_Account B Where A.PartyCode=B.AccCode and A.PartyType='Subcontractor'", "Supp", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (CmbPartyType.Text == "Supplier")
                            {
                                SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account", "Supp", "AccCode", "AccName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbPartyType.Text == "Subcontractor")
                            {
                                SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account", "Supp", "AccCode", "AccName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "Bank":
                        if (CmbPaymentType.Text == "Cash" || CmbPaymentType.Text == "Advance(Cash)")
                        {
                            SW.SWComSearch("Select Distinct AccCode,AccName from Tbl_CashBank where Account='Cash A/C' or account='Emp'", "Bank", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbPaymentType.Text == "Cheque" || CmbPaymentType.Text == "Advance(Cheque)")
                        {
                            SW.SWComSearch("Select Distinct AccCode,AccName from Tbl_CashBank  where Account='Bank A/C'", "Bank", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        private void InnerDataDel(DataTable DT1)
        {
            
        }
        private void InnerDataDelF2(DataTable DT1, String InvoiceNo)
        {
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {

        }

        private void BtnCancelInn_Click(object sender, EventArgs e)
        {

        }

        private void GrdSupplierPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
          
        }

        private void GrdSSupplierPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSSupplierPayment.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSSupplierPayment.CurrentCell.ColumnIndex == 5)
                    {
                        FrmSupplierPayment_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP2.Enabled = false;
                        string Pay = Convert.ToString(GrdSSupplierPayment.CurrentRow.Cells[0].Value);
                        //string[] Payment;
                        //Payment = Pay.Split("/".ToCharArray());
                        TxtPaymentNo.Text = Pay.ToString().Substring(6);
                        //TxtAccountYear.Text = Payment[1];                        
                        txtCodeGen.Text = SW.SWGet_Name("Codegen", "Tbl_SupplierPaymentHt", "PaymentNo", Pay);
                       
                        DisplayDtTable("SelectDt");
                        DisplayHeaderTable("SelectHd");
                        //DisplayInner(Receipt, "SelectDtInner");
                        TbCtrlSupplierPayment.SelectedTab = Add;
                       // TxtCustName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSSupplierPayment.CurrentCell.ColumnIndex == 6)
                    {
                        FrmSupplierPayment_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectSupplierPayment(Convert.ToString(GrdSSupplierPayment.CurrentRow.Cells[0].Value), "Delete","","","");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSSupplierPayment.CurrentRow.Cells[0].Value), "GSP", "Delete");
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
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            //try
            //{

            //    if (GrdSupplierPayment.CurrentRow.Cells[0].Value != string.Empty)
            //    {
            //        string str = null;
            //        str = DataTab.ToString();
            //        if (st == "DtData1")
            //        {
            //            GrdCustRecptInn.Rows.Clear();
            //            int inti = 0;
            //            int intj = 0;
            //            intj = DataTab.Rows.Count;
            //            int intr = 0;
            //            intr = 0;
            //            for (inti = 0; inti <= intj - 1; inti++)
            //            {
            //                if ((DtData1.Rows[inti]["ReceiptNo"].ToString() == TxtPaymentNo.Text + "/" + TxtAccountYear.Text.Trim()) & (DtData1.Rows[inti]["InvoiceNo"].ToString() == Convert.ToString(GrdSupplierPayment.CurrentRow.Cells[0].Value)))
            //                {
            //                    GrdCustRecptInn.Rows.Add();

            //                    if (DataTab.Rows[inti]["ChkSelect"].ToString() == "1")
            //                    {
            //                        GrdCustRecptInn.Rows[intr].Cells[5].Value = true;
            //                    }
            //                    else
            //                    {
            //                        GrdCustRecptInn.Rows[intr].Cells[5].Value = false;
            //                    }
            //                    GrdCustRecptInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReptNo"].ToString();
            //                    GrdCustRecptInn.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab.Rows[inti]["ReptDate"]).ToString("dd/MM/yyyy");
            //                    GrdCustRecptInn.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["BankName"].ToString();
            //                    GrdCustRecptInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["CheckDD"].ToString();
            //                    GrdCustRecptInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Amount"].ToString();
            //                    GrdCustRecptInn.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["BillAmount"].ToString();
            //                    intr += 1;
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TpCustReceipt_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSupplierPayment.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdSupplierPayment.Rows.Clear();
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        GrdSupplierPayment.Rows.Clear();
                        CodeGen();
                        StrAction = "Save";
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

        private void FillGrid()
        {
            try
            {
                GrdSSupplierPayment.Rows.Clear();
                dt = BL.SelectSupplierPayment("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSSupplierPayment.Rows.Add();
                        GrdSSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["PaymentNo"].ToString();
                        GrdSSupplierPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PaymentDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSSupplierPayment.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                        GrdSSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                        GrdSSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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

        private void TxtSPaymentNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Payment");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void TxtSPaymentNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Payment");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void TxtSPaymentNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPaymentNo.Text != "")
                {
                    dt = BL.SelectSupplierPayment(TxtSPaymentNo.Text, "TextChanged", "", "", "");
                    GrdSSupplierPayment.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSSupplierPayment.Rows.Add();
                            GrdSSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["PaymentNo"].ToString();
                            GrdSSupplierPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PaymentDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSSupplierPayment.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                            GrdSSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                            GrdSSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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

        private void TxtSPaymentNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPaymentNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSPaymentNo, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPaymentNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Payment");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        public void DisplayHeaderTable(String Type)
        {
            try
            {
                string PaymentNo = Convert.ToString(GrdSSupplierPayment.CurrentRow.Cells[0].Value);
                dt = BL.SelectSupplierPayment(PaymentNo, "SelectHd", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtPaymentDate.Text = Convert.ToDateTime(dt.Rows[0]["PaymentDate"].ToString()).ToString("dd/MM/yyyy");
                    CmbPartyType.Text = dt.Rows[0]["PartyType"].ToString();
                    TxtSupplierCode.Text = dt.Rows[0]["SupplierCode"].ToString();
                    TxtSupplierName.Text = dt.Rows[0]["SupplierName"].ToString();
                    CmbPaymentType.Text = dt.Rows[0]["PaymentType"].ToString();
                    TxtTotalAmount.Text = dt.Rows[0]["TotalAmount"].ToString();
                    if (dt.Rows[0]["CheckCancel"].ToString() == "1")
                    {
                        CheckCancel.Checked = true;
                    }
                    else
                    {
                        CheckCancel.Checked = false;
                    }
                    if (dt.Rows[0]["AccPayee"].ToString() == "1")
                    {
                        ChkAccPayee.Checked = true;
                    }
                    else
                    {
                        ChkAccPayee.Checked = false;
                    }
                    TxtAmountInWords.Text = dt.Rows[0]["AmountInWords"].ToString();
                    TxtAccountCode.Text = dt.Rows[0]["AccountCode"].ToString();
                    TxtAccountName.Text = dt.Rows[0]["AccountName"].ToString();
                    TxtDDChequeNo.Text = dt.Rows[0]["DDCheque"].ToString();
                    TxtBankCode.Text = dt.Rows[0]["BankCode"].ToString();
                    TxtBankName.Text = dt.Rows[0]["BankName"].ToString();
                    TxtTotalAmount1.Text = dt.Rows[0]["TotalAmount1"].ToString();
                    TxtNaration.Text = dt.Rows[0]["Narration"].ToString();
                    txtPayeeName.Text = dt.Rows[0]["PayeeName"].ToString();
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = dt.Rows[0]["CancelReason"].ToString();
                    TxtConvertionValue.Text = dt.Rows[0]["ConvertionValue"].ToString();
                    TxtConvertionAmount.Text = dt.Rows[0]["ConvertionAmount"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayDtTable(String Type)
        {
            try
            {
                string PaymentNo = Convert.ToString(GrdSSupplierPayment.CurrentRow.Cells[0].Value);
                dt = BL.SelectSupplierPayment(PaymentNo, "SelectDt", "", "", "");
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
                        GrdSupplierPayment.Rows[i].Cells[13].Value = dt.Rows[i]["VoucherNo"].ToString();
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

        public void DisplayInner(String ReceiptNo, String Type)
        {
            //try
            //{
            //    DtData1 = BL.SelectCustomerReceipt(ReceiptNo,Type);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        private void CmbPaymentType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbPaymentType.Text == "Cash" || CmbPaymentType.Text == "Advance(Cash)")
                {
                    GrpAcc.Visible = true;
                    GrpCheque.Visible = false;
                }
                else if (CmbPaymentType.Text == "Cheque" || CmbPaymentType.Text == "Advance(Cheque)" || CmbPaymentType.Text == "NEFT")
                {
                    GrpCheque.Visible = true;
                    GrpAcc.Visible = false;
                }
                else
                {
                    GrpAcc.Visible = false;
                    GrpCheque.Visible = false;
                }
                if (CmbPaymentType.Text != "Advance(Cash)" || CmbPaymentType.Text != "Advance(Cheque)")
                {
                    if (StrAction == "Save")
                    {
                        GrdSupplierPayment.Rows.Clear();
                        GrdSupplierPayment.Rows.Add();
                        GrdSupplierPayment.Rows[0].Cells[0].Value = "Advance";
                        GrdSupplierPayment.Rows[0].Cells[1].Value = "";
                        GrdSupplierPayment.Rows[0].Cells[2].Value = "0.00";
                        GrdSupplierPayment.Rows[0].Cells[3].Value = "0.00";
                        GrdSupplierPayment.Rows[0].Cells[13].Value = "";
                    }
                }
                else
                {
                    //TxtTotalAmount.ReadOnly = true;
                }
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
                SW.NumbersOnly(TxtTotalAmount.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount1_KeyPress(object sender, KeyPressEventArgs e)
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
                if (TxtConvertionValue.Text == "") TxtConvertionValue.Text = "0.00";
                if (TxtTotalAmount.Text == "") TxtTotalAmount.Text = "0.00";
                String Amtwords;
                Amtwords = SW.SWAmtToWord(Convert.ToString(TxtTotalAmount.Text));
                TxtAmountInWords.Text = Amtwords.ToString();
                string ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtAccountCode.Text);
                if (ByAccountCurrencyCode == "INR")
                {
                    TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtTotalAmount.Text)), 2).ToString();
                }
                else
                {
                    if (Convert.ToDouble(TxtConvertionValue.Text) != 0)
                    {
                        TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtTotalAmount.Text) / Convert.ToDouble(TxtConvertionValue.Text)), 2).ToString();
                    }
                    else
                    {
                        TxtConvertionAmount.Text = "0.00";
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

        private void TxtAmountInWords_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSSupplierPayment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSupplierPayment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSupplierPayment_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSupplierPayment);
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
                    SW.STRowDelete(GrdSupplierPayment);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSupplierPayment.Rows.Insert(GrdSupplierPayment.CurrentRow.Index, DataGrid);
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

        private void GrdSupplierPayment_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSupplierPayment.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdSupplierPayment.CurrentRow.Cells[0].Value) == null)
                {
                    GrdSupplierPayment.CurrentRow.Cells[4].ReadOnly = true;
                    GrdSupplierPayment.CurrentRow.Cells[5].ReadOnly = true;
                    GrdSupplierPayment.CurrentRow.Cells[11].ReadOnly = true;
                }
                else
                {
                    GrdSupplierPayment.CurrentRow.Cells[4].ReadOnly = false;
                    GrdSupplierPayment.CurrentRow.Cells[5].ReadOnly = false;
                    GrdSupplierPayment.CurrentRow.Cells[11].ReadOnly = false;
                }
                SubTotal();
                LblRowInsert.Visible = true;
                if (GrdSupplierPayment.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }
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
                Double _InvoiceAmt, _AmtReceived, _Balance, _GridAmount, _TotaAmt, _TDS;
                _InvoiceAmt = 0; _AmtReceived = 0; _Balance = 0; _TotaAmt = 0;
                TotPaidAmount = 0.00;
                TotTDS = 0.00;
                for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                {
                    _InvoiceAmt = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[2].Value);
                    //GrdSupplierPayment.Rows[i].Cells[3].Value = Convert.ToDouble(_InvoiceAmt);
                    _AmtReceived = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value);
                    _GridAmount = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[3].Value);
                    _TDS = Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[5].Value);
                    //GrdSupplierPayment.Rows[i].Cells[4].Value = _GridAmount;
                    _Balance = Convert.ToDouble(_GridAmount - (_AmtReceived + _TDS));
                    if (CmbPaymentType.Text != "Advance(Cash)" && CmbPaymentType.Text != "Advance(Cheque)")
                    {
                        GrdSupplierPayment.Rows[i].Cells[6].Value = Convert.ToDouble(_Balance);
                    }
                    _TotaAmt = _TotaAmt + _AmtReceived + _TDS;
                    TotPaidAmount = TotPaidAmount + _AmtReceived;
                    TotTDS = TotTDS + _TDS;
                }
                if (CmbPaymentType.Text != "Advance Adjustment")
                {
                    TxtTotalAmount.Text = _TotaAmt.ToString(); ;
                }
                else
                {
                    if (Convert.ToDouble(TxtTotalAmount.Text) < _TotaAmt)
                    {
                        MessageBox.Show("Total Amount can not be greater then Advance" + TxtTotalAmount.Text, CompanyName);
                        for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                        {
                            GrdSupplierPayment.Rows[i].Cells[4].Value = "0.00";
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

        private void GrdSupplierPayment_CellLeave(object sender, DataGridViewCellEventArgs e)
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSPaymentNo.Clear();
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

        private void GrdCustRecptInn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustRecptInn, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    String InvoiceNo;
                    InvoiceNo = Convert.ToString(GrdSupplierPayment.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdCustRecptInn);
                    InnerDataDelF2(DtData1, InvoiceNo);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSupplierPayment.Rows.Insert(GrdCustRecptInn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustRecptInn);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustRecptInn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblInnF3Inst.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustRecptInn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {              
                LblInnF3Inst.Visible = true;
                if (GrdSupplierPayment.RowCount > 1)
                {
                    LblInnF2Del.Visible = true;
                }
                else
                {
                    LblInnF2Del.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void TxtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void TxtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void TxtSupplierCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblSupplierHelp, 0);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSupplierHelp.Visible = false;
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
                        Callsearch("Bank");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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
                    Callsearch("Bank");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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
                Callsearch("Bank");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void TxtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Bank");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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
                    Callsearch("Bank");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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
                Callsearch("Bank");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayment");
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtPaymentDate.Text= Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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
                            if (TxtSPaymentNo.Text == "")
                            {
                                dt = BL.SelectSupplierPayment("","FromDt","",TxtFrom.Text,TxtTo.Text);
                            }
                            else if (TxtSPaymentNo.Text != "")
                            {
                                dt = BL.SelectSupplierPayment(TxtSPaymentNo.Text,"FromDt1","",TxtFrom.Text,TxtTo.Text);
                            }
                            GrdSSupplierPayment.Rows.Clear();
                            if (dt.Rows.Count>0)
                            {
                                for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdSSupplierPayment.Rows.Add();
                                    GrdSSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["PaymentNo"].ToString();
                                    GrdSSupplierPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PaymentDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSSupplierPayment.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                                    GrdSSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                                    GrdSSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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
                            if (TxtSPaymentNo.Text == "")
                            {
                                dt = BL.SelectSupplierPayment("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSPaymentNo.Text != "")
                            {
                                dt = BL.SelectSupplierPayment("", "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSSupplierPayment.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSSupplierPayment.Rows.Add();
                                    GrdSSupplierPayment.Rows[i].Cells[0].Value = dt.Rows[i]["PaymentNo"].ToString();
                                    GrdSSupplierPayment.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PaymentDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSSupplierPayment.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                                    GrdSSupplierPayment.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                                    GrdSSupplierPayment.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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

        private void DTP2_Leave(object sender, EventArgs e)
        {
            try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_SupplierPaymentHt", "PaymentDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtPaymentDate.Text).ToString("yyMM"), "", "");
                if (strmaxdate != "")
                {
                    if (Convert.ToDateTime(TxtPaymentDate.Text) < Convert.ToDateTime(strmaxdate))
                    {
                        TxtPaymentDate.Text = "";
                        MessageBox.Show("Invalid Date");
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

        private void TxtPaymentDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtPaymentDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_SupplierPaymentHt", "PaymentDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtPaymentDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtPaymentDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtPaymentDate.Text = "";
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

        private void TxtBankCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                BankCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtBankCode.Text);
                if (TxtBankCode.Text == "A00037")
                {
                    CrEntryCode = "A00092";
                }
                else if (TxtBankCode.Text == "A00035")
                {
                    CrEntryCode = "A00093";
                }
                else if (TxtBankCode.Text == "A00036")
                {
                    CrEntryCode = "A00094";
                }
                else if (TxtBankCode.Text == "A00043")
                {
                    CrEntryCode = "A00095";
                }
                else
                {
                    CrEntryCode = "";
                }
                if (StrAction == "Save")
                {
                   
                    String CheckNo = "0";
                    dt = BL.SelectSupplierPayment(TxtBankCode.Text, "Bankcode","","","");
                    //qry = "select min(CheckNo) from ViwChequeList where BankCode='" + TxtBankCode.Text + "'";
                    if (dt.Rows.Count>0)
                    {
                        if (dt.Rows[0][0].ToString() == "")
                        {
                            CheckNo = "0";
                        }
                        else
                        {
                            CheckNo = (dt.Rows[0][0].ToString());
                        }
                    }
                    if (CheckNo == "0")
                    {
                        TxtDDChequeNo.Text = "";
                    }
                    else
                    {
                        TxtDDChequeNo.Text = CheckNo.ToString();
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

        private void FrmSupplierPayment_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Supplier Payments", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Supplier Payments", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                string com = txtCodeGen.Text + TxtPaymentNo.Text;
                dt = BL.UpdatePayee(com.ToString(), txtPayeeName.Text, "SupplierPayment");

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

        private void TxtConvertionValue_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtConvertionValue.Text == "") TxtConvertionValue.Text = "0.00";
                if (TxtTotalAmount.Text == "") TxtTotalAmount.Text = "0.00";
                string ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtAccountCode.Text);
                if (ByAccountCurrencyCode == "INR")
                {
                    TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtTotalAmount.Text)), 2).ToString();
                }
                else
                {
                    if (Convert.ToDouble(TxtConvertionValue.Text) != 0)
                    {
                        TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtTotalAmount.Text) / Convert.ToDouble(TxtConvertionValue.Text)), 2).ToString();
                    }
                    else
                    {
                        TxtConvertionAmount.Text = "0.00";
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

        private void TxtAccountCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtAccountCode.Text != "")
                {
                    String ByAccountCurrencyCode;
                    ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtAccountCode.Text);
                    if (ByAccountCurrencyCode!="INR")
                    {
                        LblConvertionValue.Visible = true;
                        TxtConvertionValue.Visible = true;
                        TxtConvertionAmount.Visible = true;
                        TxtConvertionValue.Tag = "N Convertion Value";
                    }
                    else
                    {
                        LblConvertionValue.Visible = false;
                        TxtConvertionValue.Visible = false;
                        TxtConvertionAmount.Visible = false;
                        TxtConvertionValue.Tag = "";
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
