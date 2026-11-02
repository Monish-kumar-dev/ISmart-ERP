using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Text.RegularExpressions;

namespace SWOT_MFG
{
    public partial class FrmExpenseJournalGST : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, MainFlag="";
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtDataService = new DataTable();
        DataTable dtDataBill = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAccountDet = new DataTable();
        DataTable DtAccountDetGST = new DataTable();
        DataTable DtAllocateService = new DataTable();
        DataTable Dt = new DataTable();
        double PNetTotal = 0;
        int _intIncNo,CurrentCell=0;
        String LState = "", VState = "";
        string allow = "";
        string TotalVal = "";
        string FlagG = "EJ";
        string gblservitax = "";
        public FrmExpenseJournalGST()
        {
            InitializeComponent();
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
            if (StrAction == "Save")
            {
                if (TxtLocationCode.Text != "")
                {
                    FlagG = "EJ";
                    TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtVoucherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                        string strmaxdate = "";
                        strmaxdate = SW.SWGetMaxDate("Tbl_ExpenseJournalHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                        if (strmaxdate.ToString() != "")
                            TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                    }
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");

                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("viwJournalIncNo", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "LocationCode", TxtLocationCode.Text,"AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                }
            }
        }
        private void CodeGennew()
        {
            if (StrAction == "Save")
            {
                if (TxtLocationCode.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                    {

                        FlagG = "EJ";
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                        if (MdlAuto.AccSerialNo == 0)
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("viwJournalIncNo", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            _intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                CodeGennew();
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

        private void InsertTable(String FlagType)
        {
            String salHead = "", Narration;
            if (StrAction == "Save")
            {
                FlagG = "EJ";
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                if (MdlAuto.AccSerialNo == 0)
                {
                    _intIncNo = SW.SWGetMaxCodeThree("viwJournalIncNo", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                else if (MdlAuto.AccSerialNo == 1)
                {
                    _intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
            }

            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtDataService = new DataTable();

            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            DataTable DtAllocate4 = new DataTable();
            String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;

            DtData2.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINo", typeof(int)));

            DataRow DRow2 = null;
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["VoucherNo"] = Convert.ToString(com);
                DRow2["MaterialCode"] = Convert.ToString(GrdBill.Rows[i].Cells[0].Value);
                DRow2["MaterialName"] = Convert.ToString(GrdBill.Rows[i].Cells[1].Value);
                DRow2["Qty"] = Convert.ToString(GrdBill.Rows[i].Cells[2].Value);
                DRow2["Rate"] = Convert.ToString(GrdBill.Rows[i].Cells[3].Value);
                DRow2["Amount"] = Convert.ToString(GrdBill.Rows[i].Cells[4].Value);
                DRow2["SINo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate1 = DtData2;
            }

            DtData3.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ByTo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("AccountCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("AccountName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Debit", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Credit", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SINo", typeof(int)));

            DataRow DRow3 = null;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["VoucherNo"] = Convert.ToString(com);
                DRow3["ByTo"] = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value);
                DRow3["AccountCode"] = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                DRow3["AccountName"] = Convert.ToString(GrdAccount.Rows[i].Cells[2].Value);
                DRow3["Debit"] = Convert.ToString(GrdAccount.Rows[i].Cells[3].Value);
                DRow3["Credit"] = Convert.ToString(GrdAccount.Rows[i].Cells[4].Value);
                DRow3["SINo"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate2 = DtData3;
            }

          

            DtDataService.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("ServiceCode", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("ServiceName", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("Amount", typeof(string)));           
            DtDataService.Columns.Add(new DataColumn("AccountLedger", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("GstPercentage", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("CGstPercentage", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("CGstAmount", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("SGstPercentage", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("SGstAmount", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("IGstPercentage", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("IGstAmount", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("UGstPercentage", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("UGstAmount", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("CGSTLedgerCode", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("SGSTLedgerCode", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("IGSTLedgerCode", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("UTGSTLedgerCode", typeof(string)));
            DtDataService.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataRow DRowSer = null;
            for (int i = 0; i < GrdService.RowCount - 1; i++)
            {
                DRowSer = DtDataService.NewRow();
                DRowSer["VoucherNo"] = Convert.ToString(com);
                DRowSer["ServiceCode"] = Convert.ToString(GrdService.Rows[i].Cells[0].Value);
                DRowSer["ServiceName"] = Convert.ToString(GrdService.Rows[i].Cells[1].Value);
                DRowSer["Qty"] = Convert.ToString(GrdService.Rows[i].Cells[2].Value);
                DRowSer["Rate"] = Convert.ToString(GrdService.Rows[i].Cells[3].Value);
                DRowSer["Amount"] = Convert.ToString(GrdService.Rows[i].Cells[4].Value);             
                DRowSer["AccountLedger"] = Convert.ToString(GrdService.Rows[i].Cells[5].Value);
                DRowSer["GstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[6].Value);
                DRowSer["CGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[7].Value);
                DRowSer["CGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[8].Value);
                DRowSer["SGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[9].Value);
                DRowSer["SGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[10].Value);
                DRowSer["IGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[11].Value);
                DRowSer["IGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[12].Value);
                DRowSer["UGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[13].Value);
                DRowSer["UGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[14].Value);
                DRowSer["NetAmount"] = Convert.ToString(GrdService.Rows[i].Cells[15].Value);
                DRowSer["CGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[16].Value);
                DRowSer["SGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[17].Value);
                DRowSer["IGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[18].Value);
                DRowSer["UTGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[19].Value);
                DRowSer["SlNo"] = Convert.ToInt32(i + 1);
                DtDataService.Rows.Add(DRowSer);
                DtAllocateService = DtDataService;
            }


            //DtData4 = new DataTable();
            //DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("CostCentreCode", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("CostCentreName", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("SINo", typeof(int)));

            //DataRow DRow4 = null;
            //for (int i = 0; i < GrdCostCenter.RowCount - 1; i++)
            //{
            //    DRow4 = DtData4.NewRow();
            //    DRow4["VoucherNo"] = Convert.ToString(com);
            //    DRow4["CostCentreCode"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[0].Value);
            //    DRow4["CostCentreName"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[1].Value);
            //    DRow4["Amount"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[2].Value);
            //    DRow4["SINo"] = Convert.ToInt32(i + 1);
            //    DtData4.Rows.Add(DRow4);
            DtAllocate3 = DtData4;
            //}
            if (txtTdsAccCode.Text != "")
            {

                for (int i = 0; i < dtDataBill.Rows.Count; i++)
                {
                    if ((dtDataBill.Rows[i]["BillNo"].ToString() != null))
                    {
                        string TDS = "";
                        if (dtDataBill.Rows[i]["BillNo"].ToString().Length > 2)
                        {
                            TDS = dtDataBill.Rows[i]["BillNo"].ToString().Substring(0, 3);
                        }
                        if (TDS == "TDS")
                        {
                            dtDataBill.Rows.RemoveAt(i);
                        }
                    }
                }

                //if (FlagType == "Insert")
                {
                    DataRow drRow;
                    drRow = dtDataBill.NewRow();
                    drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                    drRow["AgainstRef"] = "New Ref.";
                    drRow["BillNo"] = "TDS-" + dtDataBill.Rows[0][2].ToString();
                    drRow["BillDate"] = dtDataBill.Rows[0][3].ToString();
                    drRow["BillAmount"] = TxtTDSAmt.Text;
                    drRow["SlNo"] = dtDataBill.Rows.Count + 1;
                    dtDataBill.Rows.Add(drRow);
                }

            }

            DtAllocate4 = dtDataBill;

            String RndAmt, RndTax, RndEd, RndServiceTax, RndTDS, InputEligibleST, InputEligibleTax, InputEligibleED, RndTDSWithout, FormReceivedDt;

            if (ChkRndAmt.Checked == true) { RndAmt = "1"; } else { RndAmt = "0"; }
            if (ChkRoundTax.Checked == true) { RndTax = "1"; } else { RndTax = "0"; }
            if (ChkRndED.Checked == true) { RndEd = "1"; } else { RndEd = "0"; }
            if (ChkTDSRnd.Checked == true) { RndTDS = "1"; } else { RndTDS = "0"; }
            if (ChkServiceEligible.Checked == true) { InputEligibleST = "1"; } else { InputEligibleST = "0"; }
            if (ChkTdsWithoutservice.Checked == true) { RndTDSWithout = "1"; } else { RndTDSWithout = "0"; }
            if (ChkFormReceived.Checked == true) { FormReceivedDt = "1"; } else { FormReceivedDt = "0"; }
            if (ChkRoundServiceTax.Checked == true) { RndServiceTax = "1"; } else { RndServiceTax = "0"; }
            if (chkSaleTaxEligible.Checked == true) { InputEligibleTax = "1"; } else { InputEligibleTax = "0"; }
            if (ChkEdEligible.Checked == true) { InputEligibleED = "1"; } else { InputEligibleED = "0"; }
            String Cancel = "";
            if (ChkCancel.Checked == true) { Cancel = "1"; } else { Cancel = "0"; }
            int ServiceValueBased = 0;
            if (ChkServiceValue.Checked == true)
            {
                ServiceValueBased = 1;
            }

            dt = BL.InsertExpJournal(TxtLocationCode.Text, com.ToString(), TxtVoucherDate.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtBillNo.Text, TxtBillDate.Text, TxtSubTotal.Text, txtServiceValue.Text, cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text,
                txtRecipientValue.Text, txtServiceTaxApplicable.Text, txtExcisetaxCode.Text, txtExciseTaxName.Text, RndEd, InputEligibleED, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, txtLedgeCodeExcise.Text, txtLedgeNameExcise.Text, txtLedgeCodeCess.Text, txtLedgeNameCess.Text, txtLedgeCodeShCess.Text,
                txtLedgeNameShCess.Text, CmbSTType.Text, txtSaleTaxCode.Text, txtSaleTaxName.Text, InputEligibleTax, TxtSTPer.Text, TxtSTAmt.Text, txtLedgeCodeSaleTax.Text, txtLedgeNameSaleTax.Text, CmbBillType.Text, FormReceivedDt, TxtFormRecvDt.Text, RndTax, TxtDiscountPer.Text, TxtDiscountAmt.Text, TxtPackingForwardingPercent.Text, TxtPackingForwardingAmt.Text,
                TxtTotTax.Text, TxtOtherCharge.Text, TxtFreight.Text, TxtGrandTot.Text, TxtNetTot.Text, TxtRndAmt.Text, RndAmt, cmbtds.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTdsValue.Text, RndTDS, RndTDSWithout, TxtTotalDebit.Text, TxtTotalCredit.Text, TxtNarration.Text, Cancel, TxtCancelReason.Text,
                txtServicetaxCode.Text, txtServicetaxDescription.Text, txtSerTaxPer.Text, txtSerTaxAmount.Text, txtSerCessPer.Text, txtSerCessAmount.Text, txtSerShCessPer.Text, txtSerShCessAmount.Text, RndServiceTax, InputEligibleST, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, TxtOtherCharge.Text, DtAllocate2,
                DtAllocate3, TxtVoucherNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), txtCodeGen.Text, txtLedgerCodeSertax.Text, txtLedgerNameSertax.Text, txtLedgerCodeSerCess.Text, txtLedgerNameSerCess.Text, txtLedgerCodeSerShCess.Text, txtLedgerNameSerShCess.Text,
                FlagType, txtTdsAccCode.Text, txtTdsAccName.Text, txtServiceTaxAmt.Text, DtAllocate4, txtOtherValue.Text, txtProvisions.Text, txtReimbursement.Text, txtAdditionalAmount.Text, ServiceValueBased, DtAllocateService);



            DataTable DeleteDtData = new DataTable();
            DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GEJ", "Delete");

            int j = 0;
            string CreditAccount = "0";
            string DebitAccount = "0";
            string DebitAccountName = "";
            string CreditAccountName = "";
            if (ChkCancel.Checked == false)
            {
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    string ByTo = GrdAccount.Rows[i].Cells[0].Value.ToString();
                    string AccCode = GrdAccount.Rows[i].Cells[1].Value.ToString();
                    string Debit = GrdAccount.Rows[i].Cells[3].Value.ToString();
                    string Credit = GrdAccount.Rows[i].Cells[4].Value.ToString();

                    for (j = 0; j <= GrdAccount.Rows.Count - 1; j++)
                    {
                        if (CreditAccount == "0")
                        {
                            if (GrdAccount.Rows[j].Cells[0].Value.ToString() == "TO")
                            {
                                CreditAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                CreditAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                            }
                        }
                    }
                    for (j = 0; j <= GrdAccount.RowCount - 1; j++)
                    {
                        if (DebitAccount == "0")
                        {
                            if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "BY")
                            {
                                DebitAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                DebitAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                            }
                        }
                    }



                    string AccountCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    Double DrEntry = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    if (i == 0)
                    {
                        salHead = AccountCode;
                    }
                    Narration = TxtNarration.Text;
                    DataTable dtTrans = new DataTable();

                    if (ByTo == "BY")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GEJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }
                    if (ByTo == "TO")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GEJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }

                }
            }
            else
            {
                DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GEJ", "Delete");
            }


            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CurrentCell = 0;
                SW.SWCntrlsClear(this);
                Digit();
                GrdGRN.Rows.Clear();
                GrdBill.Rows.Clear();
                GrdAccount.Rows.Clear();
                GrdCostCenter.Rows.Clear();
                GrdService.Rows.Clear();
                GrdTaxDetails.Rows.Count = 1;
                DTP1.Enabled = true;
                DtData4.Clear();
                dtDataBill.Clear();
                Digit();
                txtMaterial.Text = "0.00";
                txttransporter.Text = "0.00";
                txtTdsValue.Text = "0.00";
                TxtTotalDebit.Text = "0.00";
                TxtTotalCredit.Text = "0.00";
                if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView Report2 = new FrmRptView("Reports//ExpensesJournal.rpt", ("({Tbl_ExpenseJournalHt.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                    Report2.Show();
                }

                SW.SetFunctionalrights("Accounts", "Expense Journal GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GEJ";
                DeleteDtData = BL.SelectGACTransaction(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SuppPo":
                    SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0 ", "SuppPo", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                case "SubConPo":
                    SW.SWComSearch("Select distinct PartyCode,PartyName From Tbl_VendorHd ", "SubConPo", "PartyCode", "PartyName", this, "", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Material":
                    //SW.SWComSearch("select ItemCode,ItemName,Rate,UOM From Tbl_ItemMaster", "Material", "ItemCode", "ItemName", this, "", "Material Code", "Material Name", "Desc", "Rate", "Rate", "UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Party":
                    SW.SWComSearch("select distinct PartyCode,PartyName From Tbl_ExpenseJournalHt", "Party", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Account":
                    SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0 ", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Location":
                    String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                    SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "CostCenter":
                    SW.SWComSearch("select distinct CostCenterCode,CostCenterName from Tbl_CostCenter", "CostCenter", "CostCenterCode", "CostCenterName", this, "", "CostCenter Code", "CostCenter Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "TDSAccount":
                    SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account as a,Tbl_TDSDt as b where a.acccode=b.account and   isnull(inactivestatus,0)=0", "TDSAccount", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SLocation":
                    string str = "select distinct a.LocationCode,d.LocationName from Tbl_ExpenseJournalHt a inner join Tbl_ExpenseJournalAccountDt b on a.VoucherNo=b.VoucherNo left join tbl_ExpenseBillDt c on a.VoucherNo=c.VoucherNo left join Tbl_Location d on a.LocationCode=d.LocationCode where a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtSVocherNo.Text != "Press F1 For Help")
                    {
                        str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                    }
                    if (TxtSPartyCode.Text != "")
                    {
                        str = str + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                    }

                    if (TxtSBillNo.Text != "Press F1 For Help")
                    {
                        str = str + "and" + " " + "c.BillNo=" + "'" + TxtSBillNo.Text + "'";
                    }

                    SW.SWComSearch(str, "SLocation", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "PurchBill":
                    string str1 = "select distinct a.VoucherNo,a.VoucherDate from Tbl_ExpenseJournalHt a inner join Tbl_ExpenseJournalAccountDt b on a.VoucherNo=b.VoucherNo left join tbl_ExpenseBillDt c on a.VoucherNo=c.VoucherNo left join Tbl_Location d on a.LocationCode=d.LocationCode where a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (txtSLocationCode.Text != "Press F1 For Help")
                    {
                        str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                    }
                    if (TxtSPartyCode.Text != "")
                    {
                        str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                    }

                    if (TxtSBillNo.Text != "Press F1 For Help")
                    {
                        str1 = str1 + "and" + " " + "c.BillNo=" + "'" + TxtSBillNo.Text + "'";
                    }

                    SW.SWComSearch(str1, "PurchBill", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "SPartyCode":

                    string str2 = "select distinct PartyCode,PartyName from(select distinct a.PartyCode,d.PartyName,a.AccountYear,a.VoucherNo,a.VoucherDate,c.BillNo,a.LocationCode from Tbl_ExpenseJournalHt a,Tbl_ExpenseJournalAccountDt b,tbl_ExpenseBillDt c,Tbl_VendorHd d,Tbl_Account e where a.VoucherNo=b.VoucherNo and   isnull(inactivestatus,0)=0 and  a.VoucherNo=c.VoucherNo and a.PartyCode=d.PartyCode union select distinct a.PartyCode,e.AccName,a.AccountYear,a.VoucherNo,a.VoucherDate,c.BillNo,a.LocationCode from Tbl_ExpenseJournalHt a,Tbl_ExpenseJournalAccountDt b,tbl_ExpenseBillDt c,Tbl_VendorHd d,Tbl_Account e where a.VoucherNo=b.VoucherNo and   isnull(e.inactivestatus,0)=0 and  a.VoucherNo=c.VoucherNo and a.PartyCode=e.AccCode)a where a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'   and PartyCode like '%VC%' ";

                    if (txtSLocationCode.Text != "Press F1 For Help")
                    {
                        str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                    }
                    if (TxtSVocherNo.Text != "Press F1 For Help")
                    {
                        str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                    }

                    if (TxtSBillNo.Text != "Press F1 For Help")
                    {
                        str2 = str2 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                    }

                    SW.SWComSearch(str2, "SPartyCode", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "SBillNo":
                    string str3 = "select distinct c.BillNo,c.BillDate from Tbl_ExpenseJournalHt a,Tbl_ExpenseJournalAccountDt b,tbl_ExpenseBillDt c,Tbl_VendorHd d where a.VoucherNo=b.VoucherNo and  a.VoucherNo=c.VoucherNo and a.PartyCode=d.PartyCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (txtSLocationCode.Text != "Press F1 For Help")
                    {
                        str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                    }
                    if (TxtSVocherNo.Text != "Press F1 For Help")
                    {
                        str3 = str3 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                    }

                    if (TxtSPartyCode.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                    }

                    SW.SWComSearch(str3, "SBillNo", "c.BillNo", "c.BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;
                case "GSTTax":
                    SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='GST'", "GSTTax", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Service":
                    SW.SWComSearch(" Select ServiceCode,ServiceName from tbl_service where  1=1", "Service", "ServiceCode", "ServiceName", this, "Where", "Service Code", "Service Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }
        public void TDSValueCalculated()
        {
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
            CalculateNetTotal();
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "SLocation":
                    txtSLocationCode.Text = FrmView.listvar;
                    txtSLocationName.Text = FrmView.ListSubVar;
                    break;

                case "GSTTax":
                    int RowCountG = GrdService.RowCount;
                    if ((GrdService.CurrentCell.RowIndex + 1) == RowCountG)
                    {
                        GrdService.Rows[RowCountG - 1].Cells[5].Value = FrmView.listvar;
                        GrdService.Rows[RowCountG - 1].Cells[6].Value = FrmView.ListSubVar1;
                        GrdService.Rows[RowCountG - 1].Cells[16].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.Rows[RowCountG - 1].Cells[17].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.Rows[RowCountG - 1].Cells[18].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.Rows[RowCountG - 1].Cells[19].Value = SW.SWGet_Name("AccCode4", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                    }
                    else
                    {
                        GrdService.CurrentRow.Cells[5].Value = FrmView.listvar;
                        GrdService.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                        GrdService.CurrentRow.Cells[16].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.CurrentRow.Cells[17].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.CurrentRow.Cells[18].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.CurrentRow.Cells[19].Value = SW.SWGet_Name("AccCode4", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                    }
                    break;

                case "Service":
                    int RowCountG1 = GrdService.RowCount;
                    if ((GrdService.CurrentCell.RowIndex + 1) == RowCountG1)
                    {
                        GrdService.Rows[RowCountG1 - 1].Cells[0].Value = FrmView.listvar;
                        GrdService.Rows[RowCountG1 - 1].Cells[1].Value = FrmView.ListSubVar;
                 
                    }
                    else
                    {
                        GrdService.CurrentRow.Cells[0].Value = FrmView.listvar;
                        GrdService.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                     
                    }
                    break;

                case "SPartyCode":
                    TxtSPartyCode.Text = FrmView.listvar;
                    TxtSPartyName.Text = FrmView.ListSubVar;
                    break;

                case "SBillNo":
                    TxtSBillNo.Text = FrmView.listvar;

                    break;

                case "SuppPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    dtDataBill.Clear();
                    //  DisplayDtSupplier(FrmView.listvar);
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (TxtPartyCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                    }
                    CmbPartyType.Focus();
                       DataTable DtTs = new DataTable();

                                   DtTs = BL.SelectPurDetails(FrmView.listvar, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                                   if (DtTs.Rows.Count > 0)
                                   {
                                       Digit();
                                       string TDSAffected = "", ServiceTaxAffected = "";
                                       string TDSCategory = "";

                                       if (DtTs.Rows[0]["TDSAffected"].ToString() != "")
                                       {
                                           TDSAffected = DtTs.Rows[0]["TDSAffected"].ToString();
                                       }
                                       if (DtTs.Rows[0]["ServiceTaxAffected"].ToString() != "")
                                       {
                                           ServiceTaxAffected = DtTs.Rows[0]["ServiceTaxAffected"].ToString();
                                       }
                                       cmbtds.Text = TDSAffected.ToString();
                                       if (ServiceTaxAffected == "YES")
                                       {
                                           cmbSeriveType.Text = DtTs.Rows[0]["ServiceTaxCategory"].ToString();
                                       }
                                       if (TDSAffected == "YES")
                                       {
                                           if (DtTs.Rows[0]["TDSCategory"].ToString() != "")
                                           {
                                               TDSCategory = DtTs.Rows[0]["TDSCategory"].ToString();
                                           }
                                           DataTable DtTds = new DataTable();
                                           DtTds = BL.SelectPurDetails(TDSCategory, "TDSTypeCode", MdlAuto.StrAccYear, "", "", "", "", "", "", "");

                                           if (DtTds.Rows.Count > 0)
                                           {
                                               txtTdsTypeCode.Text = DtTds.Rows[0]["TDSTypeCode"].ToString();
                                               txtTdsTypeName.Text = DtTds.Rows[0]["TDSTypeName"].ToString();
                                               txtTdsValue.Text = (Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)).ToString();

                                               dt = BL.SelectExpenseJournal(TxtPartyCode.Text, "Company", MdlAuto.StrAccYear, "", "", "");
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
                                                               txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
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
                                                               txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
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
                                                               txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                                           }

                                                       }
                                                   }

                                               }
                                           }
                                       }
                                   }
                    break;
                case "TDSAccount":
                    txtTdsAccCode.Text = FrmView.listvar;
                    txtTdsAccName.Text = FrmView.ListSubVar;
                    break;

                case "ServiceTax":
                    txtServicetaxCode.Text = FrmView.listvar;
                    txtServicetaxDescription.Text = FrmView.ListSubVar;
                    DataTable dtServiceTax = new DataTable();
                    dtServiceTax = BL.SelectExpenseJournal(txtServicetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                    if (dtServiceTax.Rows.Count > 0)
                    {
                        if (dtServiceTax.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtSerTaxPer.Text = Convert.ToDouble(dtServiceTax.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgerCodeSertax.Text = dtServiceTax.Rows[0]["AccCode1"].ToString();
                            txtLedgerNameSertax.Text = dtServiceTax.Rows[0]["SDescription1"].ToString();

                        }
                        if (dtServiceTax.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            txtSerCessPer.Text = Convert.ToDouble(dtServiceTax.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtLedgerCodeSerCess.Text = dtServiceTax.Rows[0]["AccCode2"].ToString();
                            txtLedgerNameSerCess.Text = dtServiceTax.Rows[0]["SDescription2"].ToString();
                        }
                        if (dtServiceTax.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            txtSerShCessPer.Text = Convert.ToDouble(dtServiceTax.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtLedgerCodeSerShCess.Text = dtServiceTax.Rows[0]["AccCode3"].ToString();
                            txtLedgerNameSerShCess.Text = dtServiceTax.Rows[0]["SDescription3"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;
                case "ExciseTax":
                    txtExcisetaxCode.Text = FrmView.listvar;
                    txtExciseTaxName.Text = FrmView.ListSubVar;
                    DataTable DtExcise = new DataTable();
                    DtExcise = BL.SelectExpenseJournal(txtExcisetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                    if (DtExcise.Rows.Count > 0)
                    {
                        if (DtExcise.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtEdPer.Text = Convert.ToDouble(DtExcise.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeExcise.Text = DtExcise.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameExcise.Text = DtExcise.Rows[0]["SDescription1"].ToString();

                        }
                        if (DtExcise.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            TxtCessPer.Text = Convert.ToDouble(DtExcise.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtLedgeCodeCess.Text = DtExcise.Rows[0]["AccCode2"].ToString();
                            txtLedgeNameCess.Text = DtExcise.Rows[0]["SDescription2"].ToString();
                        }
                        if (DtExcise.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            TxtShCessPer.Text = Convert.ToDouble(DtExcise.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtLedgeCodeShCess.Text = DtExcise.Rows[0]["AccCode3"].ToString();
                            txtLedgeNameShCess.Text = DtExcise.Rows[0]["SDescription3"].ToString();
                        }
                        CalculateNetTotal();
                    }

                    break;
                case "SalesTax":
                    txtSaleTaxCode.Text = FrmView.listvar;
                    txtSaleTaxName.Text = FrmView.ListSubVar;
                    DataTable dtSaleTax = new DataTable();
                    dtSaleTax = BL.SelectExpenseJournal(txtSaleTaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                    if (dtSaleTax.Rows.Count > 0)
                    {
                        if (dtSaleTax.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSTPer.Text = Convert.ToDouble(dtSaleTax.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeSaleTax.Text = dtSaleTax.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameSaleTax.Text = dtSaleTax.Rows[0]["SDescription1"].ToString();
                            CmbBillType.Text = dtSaleTax.Rows[0]["AffectedForm"].ToString();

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
                    DataTable dtCompany = new DataTable();
                    dtCompany = BL.SelectExpenseJournal(TxtPartyCode.Text, "Company", MdlAuto.StrAccYear, "", "", "");
                    if (dtCompany.Rows.Count > 0)
                    {

                        if (dtCompany.Rows[0]["Company"].ToString() != "")
                        {
                            if (dtCompany.Rows[0]["Company"].ToString() == "Company")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "");
                                if (dt1.Rows.Count > 0)
                                {
                                    TxtTDSPer.Text = dt1.Rows[0]["Company"].ToString();
                                    txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                }

                            }
                            else if (dtCompany.Rows[0]["Company"].ToString() == "Firm")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "");
                                if (dt1.Rows.Count > 0)
                                {

                                    TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                    txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                }

                            }
                            else if (dtCompany.Rows[0]["Company"].ToString() == "Individual")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "");
                                if (dt1.Rows.Count > 0)
                                {
                                    TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                    txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                }

                            }
                        }

                    }
                    //TxtTDSPer.Text = "2";
                    CalculateNetTotal();
                    break;
                case "SubConPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    // DisplayDtSubContractor(FrmView.listvar);
                    //  DisplayDtSupplier(FrmView.listvar);
                    TxtSubTotal.Focus();
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                     if (TxtPartyCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                    }
                    break;

                case "Party":
                    TxtSPartyCode.Text = FrmView.listvar;
                    TxtSVocherNo.Clear();
                    break;

                case "PurchBill":
                    TxtSVocherNo.Text = FrmView.listvar;
                    TxtSPartyCode.Clear();
                    break;
                case "Account":
                   int RowCount = GrdAccount.RowCount;
                    if ((GrdAccount.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = GrdAccount.RowCount;
                        GrdAccount.Rows.Add();
                        GrdAccount.Rows[RowCount - 1].Cells[0].Value = "BY";
                        GrdAccount.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                        GrdAccount.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                        GrdAccount.Rows[RowCount - 1].Cells[3].Value = Convert.ToDouble(TxtGrandTot.Text);
                        GrdAccount.Rows[RowCount - 1].Cells[4].Value = "0.00";
                        GrdAccount.Rows[RowCount - 1].Cells[3].Selected = true;
                        GrdAccount.CurrentCell = GrdAccount.Rows[RowCount - 1].Cells[3];
                        if (GrdAccount.CurrentCell.RowIndex == 0)
                        {
                            DataTable dtservice = new DataTable();

                            dtservice = BL.SelectExpenseJournal(FrmView.listvar, "AccountServiceTax", MdlAuto.StrAccYear, "", "", "");
                            if (dtservice.Rows.Count > 0)
                            {
                                string servicetaxCate = "";
                                string servieaffected = "";
                                if (dtservice.Rows[0]["ServiceTaxAffected"].ToString() != "")
                                {
                                    servieaffected = dtservice.Rows[0]["ServiceTaxAffected"].ToString();
                                }
                                txtServiceTaxApplicable.Text = servieaffected.ToString();
                                if (servieaffected == "YES")
                                {
                                    if (dtservice.Rows[0]["ServiceTaxCategory"].ToString() != "")
                                    {
                                        servicetaxCate = dtservice.Rows[0]["ServiceTaxCategory"].ToString();
                                    }
                                    cmbSeriveType.Text = servicetaxCate;
                                    gblservitax = servicetaxCate;
                                    dt = BL.SelectExpenseJournal(servicetaxCate, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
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
                                            CalculateNetTotal();
                                        }
                                    }
                                }



                            }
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
                                DtTds = BL.SelectExpenseJournal(TDSCategory, "TDSTypeCode", MdlAuto.StrAccYear, "", "", "");

                                if (DtTds.Rows.Count > 0)
                                {
                                    txtTdsTypeCode.Text = DtTds.Rows[0]["TDSTypeCode"].ToString();
                                    txtTdsTypeName.Text = DtTds.Rows[0]["TDSTypeName"].ToString();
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
                                    dt = BL.SelectExpenseJournal(TxtPartyCode.Text, "Company", MdlAuto.StrAccYear, "", "", "");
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
                                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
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
                                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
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
                                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                                }

                                            }
                                        }

                                    }
                                }
                            }
                        }

                    }
                    else
                    {
                        GrdAccount.CurrentRow.Cells[1].Value = FrmView.listvar;
                        GrdAccount.CurrentRow.Cells[2].Value = FrmView.ListSubVar;

                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                        {
                            GrdAccount.CurrentRow.Cells[3].Value = "0.00";
                            GrdAccount.CurrentRow.Cells[4].Selected = true;
                            GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[4];
                        }
                        else
                        {
                            GrdAccount.CurrentRow.Cells[4].Value = "0.00";
                            GrdAccount.CurrentRow.Cells[3].Selected = true;
                            GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[3];
                        }
                        if (GrdAccount.CurrentRow.Index == 0)
                        {
                            DataTable dtservice = new DataTable();

                            dtservice = BL.SelectExpenseJournal(FrmView.listvar, "AccountServiceTax", MdlAuto.StrAccYear, "", "", "");
                            if (dtservice.Rows.Count > 0)
                            {
                                string servicetaxCate = "";
                                string servieaffected = "";
                                if (dtservice.Rows[0]["ServiceTaxAffected"].ToString() != "")
                                {
                                    servieaffected = dtservice.Rows[0]["ServiceTaxAffected"].ToString();
                                }
                                txtServiceTaxApplicable.Text = servieaffected.ToString();
                                if (servieaffected == "YES")
                                {
                                    if (dtservice.Rows[0]["ServiceTaxCategory"].ToString() != "")
                                    {
                                        servicetaxCate = dtservice.Rows[0]["ServiceTaxCategory"].ToString();
                                    }
                                    cmbSeriveType.Text = servicetaxCate;
                                    gblservitax = cmbSeriveType.Text;
                                    dt = BL.SelectExpenseJournal(servicetaxCate, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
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
                                            CalculateNetTotal();
                                        }
                                    }
                                }
                            }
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
                                DtTds = BL.SelectExpenseJournal(TDSCategory, "TDSTypeCode", MdlAuto.StrAccYear, "", "", "");

                                if (DtTds.Rows.Count > 0)
                                {
                                    txtTdsTypeCode.Text = DtTds.Rows[0]["TDSTypeCode"].ToString();
                                    txtTdsTypeName.Text = DtTds.Rows[0]["TDSTypeName"].ToString();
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
                                    dt = BL.SelectExpenseJournal(TxtPartyCode.Text, "Company", MdlAuto.StrAccYear, "", "", "");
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
                                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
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
                                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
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
                                                    txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                                }

                                            }
                                        }

                                    }
                                }
                            }
                        }

                    }
                    CalculateNetTotal();
                    break;
            
                case "Material":
                    RowCount = GrdBill.RowCount;
                    if ((GrdBill.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdBill, FrmView.listvar, 0))
                        {
                            RowCount = GrdBill.RowCount;
                            GrdBill.Rows.Add();
                            GrdBill.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdBill.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdBill.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                            GrdBill.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdBill.CurrentCell = GrdBill.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdBill, FrmView.listvar, 0))
                        {
                            GrdBill.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdBill.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdBill.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            GrdBill.CurrentRow.Cells[2].Selected = true;
                            GrdBill.CurrentCell = GrdGRN.CurrentRow.Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                        }
                    }
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    //TxtLocCode.Text = FrmView.listvar;
                    TxtLocName.Text = FrmView.ListSubVar;
                    CodeGen();
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                     if (TxtPartyCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                    }
                    TxtVoucherDate.Focus();
                      
                    break;

                case "CostCenter":
                    RowCount = GrdCostCenter.RowCount;
                    if ((GrdCostCenter.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdBill, FrmView.listvar, 0))
                        {
                            RowCount = GrdCostCenter.RowCount;
                            GrdCostCenter.Rows.Add();
                            GrdCostCenter.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdCostCenter.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            //GrdCostCenter.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                            GrdCostCenter.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdCostCenter.CurrentCell = GrdBill.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("This CostCenter Code Is Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdBill, FrmView.listvar, 0))
                        {
                            GrdBill.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdBill.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            //GrdBill.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            GrdBill.CurrentRow.Cells[3].Selected = true;
                            GrdBill.CurrentCell = GrdGRN.CurrentRow.Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("This CostCenter Code Is Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }

        public void DisplayHeaderTable(String Type, String VoucheNo)
        {
           // String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
            DataTable dt1 = new DataTable();


            dt1 = BL.SelectExpenseJournal(VoucheNo, "SelectHd", "", "", "", "");
            if (dt1.Rows.Count > 0)
            {
                TxtLocationCode.Text = dt1.Rows[0]["LocationCode"].ToString();
                TxtVoucherNo.Text = VoucheNo.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                if (Convert.ToString(dt1.Rows[0]["VoucherDate"]) == "")
                {
                    TxtVoucherDate.Text = "";
                }
                else
                {
                    TxtVoucherDate.Text = Convert.ToDateTime(dt1.Rows[0]["VoucherDate"]).ToString("dd/MM/yyyy");
                }
                TxtAccountYear.Text = dt1.Rows[0]["AccountYear"].ToString();
                TxtPartyCode.Text = dt1.Rows[0]["PartyCode"].ToString();
                TxtBillNo.Text = dt1.Rows[0]["BillNo"].ToString();
                if (Convert.ToString(dt1.Rows[0]["BillDate"]) == "")
                {
                    TxtBillDate.Text = "";
                }
                else
                {
                    TxtBillDate.Text = Convert.ToDateTime(dt1.Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                }
                TxtSubTotal.Text = dt1.Rows[0]["GoodsValue"].ToString();
                txtServiceValue.Text = dt1.Rows[0]["ServiceValue"].ToString();
                cmbSeriveType.Text = dt1.Rows[0]["ServiceType"].ToString();
                txtTaxableValuePer.Text = dt1.Rows[0]["TaxableValuePer"].ToString();
                txtTaxableValue.Text = dt1.Rows[0]["TaxableValueAmount"].ToString();
                txtProviderPer.Text = dt1.Rows[0]["ProviderPer"].ToString();
                txtProviderValue.Text = dt1.Rows[0]["ProviderAmount"].ToString();
                txtRecipientPer.Text = dt1.Rows[0]["RecipientPer"].ToString();
                txtRecipientValue.Text = dt1.Rows[0]["RecipientAmount"].ToString();
                txtServiceTaxApplicable.Text = dt1.Rows[0]["ServiceTax"].ToString();
                txtExcisetaxCode.Text = dt1.Rows[0]["EDDescriptionCode"].ToString();
                txtExciseTaxName.Text = dt1.Rows[0]["EDDescriptionName"].ToString();
                if (dt1.Rows[0]["ChkRoundED"].ToString() == "1")
                {
                    ChkRndED.Checked = true;
                }
                else
                {
                    ChkRndED.Checked = false;
                }
                if (dt1.Rows[0]["ChkInputEligibleED"].ToString() == "1")
                {
                    ChkEdEligible.Checked = true;
                }
                else
                {
                    ChkEdEligible.Checked = false;
                }
                txtEdPer.Text = dt1.Rows[0]["EDTaxPer"].ToString();
                txtEdAmount.Text = dt1.Rows[0]["EDTaxAmount"].ToString();
                TxtCessPer.Text = dt1.Rows[0]["EDCessPer"].ToString();
                TxtCessAmt.Text = dt1.Rows[0]["EDCessAmount"].ToString();
                TxtShCessPer.Text = dt1.Rows[0]["EDSHCessPer"].ToString();
                TxtShCessAmt.Text = dt1.Rows[0]["EDSHCessAmt"].ToString();
                txtLedgeCodeExcise.Text = dt1.Rows[0]["EDLedgerCode"].ToString();
                txtLedgeNameExcise.Text = dt1.Rows[0]["EDLedgerName"].ToString();
                txtLedgeCodeCess.Text = dt1.Rows[0]["EDCessLedgerCode"].ToString();
                txtLedgeNameCess.Text = dt1.Rows[0]["EDCessLedgerName"].ToString();
                txtLedgeCodeShCess.Text = dt1.Rows[0]["EDSHCessLedgerCode"].ToString();
                txtLedgeNameShCess.Text = dt1.Rows[0]["EDSHCessLedgerName"].ToString();
                CmbSTType.Text = dt1.Rows[0]["TaxType"].ToString();
                txtSaleTaxCode.Text = dt1.Rows[0]["TaxDescriptionCode"].ToString();
                txtSaleTaxName.Text = dt1.Rows[0]["TaxDescriptionName"].ToString();
                if (dt1.Rows[0]["ChkTaxInputEligible"].ToString() == "1")
                {
                    chkSaleTaxEligible.Checked = true;
                }
                else
                {
                    chkSaleTaxEligible.Checked = false;
                }
                TxtSTPer.Text = dt1.Rows[0]["SalesTaxPer"].ToString();
                TxtSTAmt.Text = dt1.Rows[0]["SalesTaxAmount"].ToString();
                txtLedgeCodeSaleTax.Text = dt1.Rows[0]["SalesLedgerCode"].ToString();
                txtLedgeNameSaleTax.Text = dt1.Rows[0]["SalesLedgerName"].ToString();
                CmbBillType.Text = dt1.Rows[0]["BillType"].ToString();
                if (dt1.Rows[0]["ChkFormReceived"].ToString() == "1")
                {
                    ChkFormReceived.Checked = true;
                }
                else
                {
                    ChkFormReceived.Checked = false;
                }
                if (Convert.ToString(dt1.Rows[0]["FormReceivedDate"]) == "")
                {
                    TxtFormRecvDt.Text = "";
                }
                else
                {
                    TxtFormRecvDt.Text = Convert.ToDateTime(dt1.Rows[0]["FormReceivedDate"]).ToString("dd/MM/yyyy");
                }
                if (dt1.Rows[0]["ChkRoundTax"].ToString() == "1")
                {
                    ChkRoundTax.Checked = true;
                }
                else
                {
                    ChkRoundTax.Checked = false;
                }
                TxtDiscountPer.Text = dt1.Rows[0]["DiscountPer"].ToString();
                TxtDiscountAmt.Text = dt1.Rows[0]["DiscountAmount"].ToString();
                TxtPackingForwardingPercent.Text = dt1.Rows[0]["PackingPer"].ToString();
                TxtPackingForwardingAmt.Text = dt1.Rows[0]["PackingAmount"].ToString();
                TxtTotTax.Text = dt1.Rows[0]["TaxTotal"].ToString();
                TxtOtherCharge.Text = dt1.Rows[0]["OtherCharges"].ToString();
                TxtFreight.Text = dt1.Rows[0]["Freight"].ToString();
                TxtGrandTot.Text = dt1.Rows[0]["GrandTotal"].ToString();
                TxtNetTot.Text = dt1.Rows[0]["NetTotal"].ToString();
                TxtRndAmt.Text = dt1.Rows[0]["RoundAmount"].ToString();
                if (dt1.Rows[0]["ChkRound"].ToString() == "1")
                {
                    ChkRndAmt.Checked = true;
                }
                else
                {
                    ChkRndAmt.Checked = false;
                }
                cmbtds.Text = dt1.Rows[0]["TDS"].ToString();
                txtTdsTypeCode.Text = dt1.Rows[0]["TDSTypeCode"].ToString();
                txtTdsTypeName.Text = dt1.Rows[0]["TDSTypeName"].ToString();
                TxtTDSPer.Text = dt1.Rows[0]["TDSPer"].ToString();
                TxtTDSAmt.Text = dt1.Rows[0]["TDSAmount"].ToString();
                txtTdsValue.Text = dt1.Rows[0]["TDSValue"].ToString();
                if (dt1.Rows[0]["ChkRoundTDS"].ToString() == "1")
                {
                    ChkTDSRnd.Checked = true;
                }
                else
                {
                    ChkTDSRnd.Checked = false;
                }
                if (dt1.Rows[0]["ChkTDSWithoutService"].ToString() == "1")
                {
                    ChkTdsWithoutservice.Checked = true;
                }
                else
                {
                    ChkTdsWithoutservice.Checked = false;
                }
                TxtTotalDebit.Text = dt1.Rows[0]["TotalDebit"].ToString();
                TxtTotalCredit.Text = dt1.Rows[0]["TotalCredit"].ToString();
                TxtNarration.Text = dt1.Rows[0]["Narration"].ToString();
                if (dt1.Rows[0]["ChkCancel"].ToString() == "1")
                {
                    ChkCancel.Checked = true;
                }
                else
                {
                    ChkCancel.Checked = false;
                }
                TxtCancelReason.Text = dt1.Rows[0]["Reason"].ToString();
                txtServicetaxCode.Text = dt1.Rows[0]["STDescriptionCode"].ToString();
                txtServicetaxDescription.Text = dt1.Rows[0]["STDescriptionName"].ToString();
                txtSerTaxPer.Text = dt1.Rows[0]["ServiceTaxPer"].ToString();
                txtSerTaxAmount.Text = dt1.Rows[0]["ServiceTaxAmount"].ToString();
                txtSerCessPer.Text = dt1.Rows[0]["STCessPer"].ToString();
                txtSerCessAmount.Text = dt1.Rows[0]["STCessAmount"].ToString();
                txtSerShCessPer.Text = dt1.Rows[0]["STSHCessPer"].ToString();
                txtSerShCessAmount.Text = dt1.Rows[0]["STSHCessAmount"].ToString();
                if (dt1.Rows[0]["ChkSTRountAmt"].ToString() == "1")
                {
                    ChkRoundServiceTax.Checked = true;
                }
                else
                {
                    ChkRoundServiceTax.Checked = false;
                }

                if (dt1.Rows[0]["ChkSTInputEligible"].ToString() == "1")
                {
                    ChkServiceEligible.Checked = true;
                }
                else
                {
                    ChkServiceEligible.Checked = false;
                }
                txtTds30kvalue.Text = dt1.Rows[0]["Below30000PerAnnum"].ToString();
                txtTdsAdvance.Text = dt1.Rows[0]["TDSDeducted"].ToString();
                txttransporter.Text = dt1.Rows[0]["TransPorter"].ToString();
                txtMaterial.Text = dt1.Rows[0]["Material"].ToString();
                TxtOtherCharge.Text = dt1.Rows[0]["Others"].ToString();
                txtCodeGen.Text = dt1.Rows[0]["Codegen"].ToString();
                TxtPartyName.Text = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[3].Value);
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtLedgerCodeSertax.Text = dt1.Rows[0]["SerTaxLedgerCode"].ToString();
                txtLedgerNameSertax.Text = dt1.Rows[0]["SerTaxLedgerName"].ToString();
                txtLedgerCodeSerCess.Text = dt1.Rows[0]["SerTaxCessLedgerCode"].ToString();
                txtLedgerNameSerCess.Text = dt1.Rows[0]["SerTaxCessLedgerName"].ToString();
                txtLedgerCodeSerShCess.Text = dt1.Rows[0]["SerTaxSHCessLedgerCode"].ToString();
                txtLedgerNameSerShCess.Text = dt1.Rows[0]["SerTaxSHCessLedgerName"].ToString();
                txtTdsAccCode.Text = dt1.Rows[0]["TdsAccCode"].ToString();
                txtTdsAccName.Text = dt1.Rows[0]["TdsAccName"].ToString();
                txtServiceTaxAmt.Text = dt1.Rows[0]["SerTaxAmount"].ToString();
                txtOtherValue.Text = dt1.Rows[0]["OtherValue"].ToString();
                txtProvisions.Text = dt1.Rows[0]["Provisions"].ToString();
                txtReimbursement.Text = dt1.Rows[0]["reimbursement"].ToString();
                txtAdditionalAmount.Text = dt1.Rows[0]["AdditionalAmount"].ToString();
                if (Convert.ToInt16(dt1.Rows[0]["ServiceValueBased"]) == 1)
                {
                    ChkServiceValue.Checked = true;
                }
                else
                {
                    ChkServiceValue.Checked = false;
                }

                TxtPartyName.Text = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", TxtPartyCode.Text);
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (TxtPartyCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                }

            }
        }
        private void SubTotal()
        {
            Double _Amount, _GridAmount, _TotalAmt, GST, GST1, CGST, SGST, IGST, UTGST, _Tax, _Net;
            _Amount = 0; _TotalAmt = 0; GST = 0; GST1 = 0; CGST = 0; SGST = 0; IGST = 0; UTGST = 0; _Tax = 0; _Net = 0;
            DtAccountDet.Rows.Clear();
            for (int i = 0; i < GrdService.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdService.Rows[i].Cells[4].Value);
                GrdService.Rows[i].Cells[4].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdService.Rows[i].Cells[4].Value);
                if (Convert.ToDouble(GrdService.Rows[i].Cells[6].Value) > 0.00)
                {
                    if (LState == VState)
                    {
                        GST = Convert.ToDouble(GrdService.Rows[i].Cells[6].Value) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = Convert.ToDouble(GrdService.Rows[i].Cells[6].Value);
                    }
                }
                else
                {
                    GST = 0.00;
                    GST1 = 0.00;
                }
                GrdService.Rows[i].Cells[7].Value = GST;
                GrdService.Rows[i].Cells[9].Value = GST;
                GrdService.Rows[i].Cells[11].Value = GST1;
                //GrdBill[i + 1, 13] = GST;
                //GrdBill[i + 1, 15] = GST;
                //GrdBill[i + 1, 17] = GST1;
                GrdService.Rows[i].Cells[8].Value = Math.Round((_Amount * GST) / 100, 2);
                GrdService.Rows[i].Cells[10].Value = Math.Round((_Amount * GST) / 100, 2);
                GrdService.Rows[i].Cells[12].Value = Math.Round((_Amount * GST1) / 100, 2);
                //GrdBill[i + 1, 14] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 16] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 18] = (_TotalAmt * GST1) / 100;
                CGST = CGST + (_Amount * GST) / 100;
                SGST = SGST + (_Amount * GST) / 100;
                IGST = IGST + (_Amount * GST1) / 100;
                UTGST = 0.00;
                _Tax = Convert.ToDouble(GrdService.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdService.Rows[i].Cells[10].Value) + Convert.ToDouble(GrdService.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdService.Rows[i].Cells[14].Value);
                _Net = Math.Round(_Amount, 2);

                GrdService.Rows[i].Cells[15].Value = Math.Round(_Net, 2);
               // GrdService.Rows[i].Cells[4].Value = Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[3].Value);



                GrdService.Rows[i].Cells[15].Value = _Net;
                _TotalAmt = _TotalAmt + _Net;


                string strAccCode = "";
                string strAccName = "";
                string MainCode = "";
                String GSTName = "";
                double amount = 0;
                DataRow DRow8;

                

                if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[0].Cells[0].Value)))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[i].Cells[0].Value)))
                    {

                        MainCode = Convert.ToString(GrdService.Rows[i].Cells[5].Value);
                        amount = Convert.ToDouble(GrdService.Rows[i].Cells[14].Value);

                        int js = 0;
                        if (LState == VState)
                        {
                            js = 2;
                        }
                        else
                        {
                            js = 1;
                        }
                        for (int j = 0; j < js; j++)
                        {

                            if (js == 2)
                            {

                                if (!string.IsNullOrEmpty(MainCode))
                                {
                                    if (j == 0)
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "SGST";
                                        amount = Convert.ToDouble(GrdService.Rows[i].Cells[8].Value);
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "CGST";
                                        amount = Convert.ToDouble(GrdService.Rows[i].Cells[10].Value);
                                    }
                                }
                                else
                                {
                                    strAccCode = ""; strAccName = ""; amount = 0.00;
                                }
                            }
                            else
                            {
                                strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode);
                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                GSTName = "IGST";
                                amount = Convert.ToDouble(GrdService.Rows[i].Cells[12].Value);
                            }

                            DRow8 = DtAccountDet.NewRow();
                            DRow8["ProductCode"] = Convert.ToString(strAccCode);
                            DRow8["MainGroup"] = Convert.ToString(GSTName);
                            DRow8["AccCode"] = Convert.ToString(strAccCode);
                            DRow8["AccName"] = Convert.ToString(strAccName);
                            DRow8["Value"] = Convert.ToDouble(amount);
                            DtAccountDet.Rows.Add(DRow8);
                        }
                    }
                }


            }
            int intCount = 0;
            Double TaxTotal = 0.00;
            GrdTaxDetails.Rows.Count = 1;
            var Results = from row in DtAccountDet.AsEnumerable()
                          select row;

            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtAccountDet.AsEnumerable()
                              group row by new { AccCode = row.Field<string>("AccCode"), AccName = row.Field<string>("AccName"), MainGroup = row.Field<string>("MainGroup") } into grp
                              select new
                              {
                                  AccCode = grp.Key.AccCode,
                                  AccName = grp.Key.AccName,
                                  MainGroup = grp.Key.MainGroup,
                                  Value = grp.Sum(r => r.Field<double>("Value"))
                              };
                foreach (var Account in newSort)
                {

                    GrdTaxDetails.Rows.Add();
                    GrdTaxDetails[intCount + 1, 1] = Account.MainGroup;
                    GrdTaxDetails[intCount + 1, 2] = Account.AccCode;
                    GrdTaxDetails[intCount + 1, 3] = Account.AccName;
                    GrdTaxDetails[intCount + 1, 4] = Account.Value;
                    TaxTotal = TaxTotal + Convert.ToDouble(GrdTaxDetails[intCount + 1, 4]);
                    intCount = intCount + 1;
                }
            }
            SW.SWRowHeaderNocomp(GrdTaxDetails);
            TxtTotTax.Text = TaxTotal.ToString();
            TxtSubTotal.Text = (_TotalAmt.ToString());
            TxtGrandTot.Text = (_TotalAmt.ToString());
            GridCalculateNetTotal();
            CalculateNetTotal();
        }
        
        public void DisplayItemDetails(String Type3, String VoucheNo)
        {
            DataTable dt2 = new DataTable();
            dt2 = BL.SelectExpenseJournal(VoucheNo, "SelectBill", "", "", "", "");
            if (dt2.Rows.Count > 0)
            {
                GrdBill.Rows.Clear();
                for (int i = 0; i < dt2.Rows.Count; i++)
                {
                    GrdBill.Rows.Add();
                    GrdBill.Rows[i].Cells[0].Value = dt2.Rows[i]["MaterialCode"].ToString();
                    GrdBill.Rows[i].Cells[1].Value = dt2.Rows[i]["MaterialName"].ToString();
                    GrdBill.Rows[i].Cells[2].Value = dt2.Rows[i]["Qty"].ToString();
                    GrdBill.Rows[i].Cells[3].Value = dt2.Rows[i]["Rate"].ToString();
                    GrdBill.Rows[i].Cells[4].Value = dt2.Rows[i]["Amount"].ToString();
                }
                SW.SWRowHeaderNo(GrdBill);
            }
        }


        public void DisplayService( String VoucheNo,String Type3)
        {
            DataTable dt2 = new DataTable();
            dt2 = BL.SelectExpenseJournal(VoucheNo, "SelectService", "", "", "", "");
            if (dt2.Rows.Count > 0)
            {
                GrdService.Rows.Clear();
                for (int i = 0; i < dt2.Rows.Count; i++)
                {
                    GrdService.Rows.Add();
                    GrdService.Rows[i].Cells[0].Value = dt2.Rows[i]["ServiceCode"].ToString();
                    GrdService.Rows[i].Cells[1].Value = dt2.Rows[i]["ServiceName"].ToString();
                    GrdService.Rows[i].Cells[2].Value = dt2.Rows[i]["Qty"].ToString();
                    GrdService.Rows[i].Cells[3].Value = dt2.Rows[i]["Rate"].ToString();
                    GrdService.Rows[i].Cells[4].Value = dt2.Rows[i]["Amount"].ToString();
                    GrdService.Rows[i].Cells[5].Value = dt2.Rows[i]["AccountLedger"].ToString();
                    GrdService.Rows[i].Cells[6].Value = dt2.Rows[i]["GstPercentage"].ToString();
                    GrdService.Rows[i].Cells[7].Value = dt2.Rows[i]["CGstPercentage"].ToString();
                    GrdService.Rows[i].Cells[8].Value = dt2.Rows[i]["CGstAmount"].ToString();
                    GrdService.Rows[i].Cells[9].Value = dt2.Rows[i]["SGstPercentage"].ToString();
                    GrdService.Rows[i].Cells[10].Value = dt2.Rows[i]["SGstAmount"].ToString();
                    GrdService.Rows[i].Cells[11].Value = dt2.Rows[i]["IGstPercentage"].ToString();
                    GrdService.Rows[i].Cells[12].Value = dt2.Rows[i]["IGstAmount"].ToString();
                    GrdService.Rows[i].Cells[13].Value = dt2.Rows[i]["UGstPercentage"].ToString();
                    GrdService.Rows[i].Cells[14].Value = dt2.Rows[i]["UGstAmount"].ToString();
                    GrdService.Rows[i].Cells[15].Value = dt2.Rows[i]["NetAmount"].ToString();
                    GrdService.Rows[i].Cells[16].Value = dt2.Rows[i]["CGSTLedgerCode"].ToString();
                    GrdService.Rows[i].Cells[17].Value = dt2.Rows[i]["SGSTLedgerCode"].ToString();
                    GrdService.Rows[i].Cells[18].Value = dt2.Rows[i]["IGSTLedgerCode"].ToString();
                    GrdService.Rows[i].Cells[19].Value = dt2.Rows[i]["UTGSTLedgerCode"].ToString();
                }
                SW.SWRowHeaderNo(GrdService);
            }
        }

        public void DisplayAccountDetails(String Type4, String VoucheNo)
        {
            DataTable dt3 = new DataTable();
            dt3 = BL.SelectExpenseJournal(VoucheNo, "SelectAccount", "", "", "", "");
            if (dt3.Rows.Count > 0)
            {
                GrdAccount.Rows.Clear();
                for (int i = 0; i < dt3.Rows.Count; i++)
                {
                    GrdAccount.Rows.Add();
                    GrdAccount.Rows[i].Cells[0].Value = dt3.Rows[i]["ByTo"].ToString();
                    GrdAccount.Rows[i].Cells[1].Value = dt3.Rows[i]["AccountCode"].ToString();
                    GrdAccount.Rows[i].Cells[2].Value = dt3.Rows[i]["AccountName"].ToString();
                    GrdAccount.Rows[i].Cells[3].Value = dt3.Rows[i]["Debit"].ToString();
                    GrdAccount.Rows[i].Cells[4].Value = dt3.Rows[i]["Credit"].ToString();
                }
            }
        }

        public void DisplayDtSupplier(String SuppCode)
        {            
            if (CmbPartyType.Text == "SubContractor")
            {
                TxtTDSPer.Text = SW.SWGet_Name("TDSPer", "Tbl_SubContHd", "SubContCode", TxtPartyCode.Text);
            }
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

        public void DisplayCostCentre(String VocheNo, String Type)
        {
            try
            {
                DataTable dt4 = new DataTable();
                GrdCostCenter.Rows.Clear();
              //  string VocherNo = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
                dt4 = BL.SelectExpenseJournal(VocheNo, "SelectCostCentre", MdlAuto.StrAccYear, "", "", "");
                DtData4 = dt4;

                DataTable dt5 = new DataTable();
                GrdBills.Rows.Clear();


                dt5 = BL.SelectExpenseJournal(VocheNo, "SelectBillDetails", "", "", "", "");
                dtDataBill = dt5;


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
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtBillDate);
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

        private void TxtVoucherDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS8, LblDate, 0);
                LblDate.Visible = true;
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
                TxtBillDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtVoucherDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Voucher Date") == false)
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

        private void TxtPurchBillType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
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

        private void TxtPurchBillType_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPurchBillType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Type");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SuppPo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SuppPo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SuppPo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void GrdGRN_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdGRN.CurrentCell.ColumnIndex == 6)
                {
                    //LblHelp1.Visible = true;
                }
                if (GrdGRN.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                if (GrdGRN.CurrentRow.Cells[1].Value != null || Convert.ToString(GrdGRN.CurrentRow.Cells[1].Value) != "")
                {
                    GrdGRN.CurrentRow.Cells[0].ReadOnly = false;
                }
                else
                {
                    GrdGRN.CurrentRow.Cells[0].ReadOnly = true;
                }

                if (StrAction == "View")
                {
                    GrdGRN.CurrentRow.Cells[0].ReadOnly = true;
                }
                else
                {
                    if (CmbGRN.Text == "With GRN")
                    {
                        if (GrdGRN.CurrentRow.Cells[1].Value != null || Convert.ToString(GrdGRN.CurrentRow.Cells[1].Value) != "")
                        {
                            GrdGRN.CurrentRow.Cells[0].ReadOnly = false;
                        }
                        else
                        {
                            GrdGRN.CurrentRow.Cells[0].ReadOnly = true;
                        }
                    }
                    else if (CmbGRN.Text == "Without GRN")
                    {
                        GrdGRN.CurrentRow.Cells[6].ReadOnly = false;
                        GrdGRN.CurrentRow.Cells[7].ReadOnly = false;
                        GrdGRN.CurrentRow.Cells[8].ReadOnly = false;
                        GrdGRN.CurrentRow.Cells[9].ReadOnly = false;
                        GrdGRN.CurrentRow.Cells[10].ReadOnly = false;
                        if (GrdGRN.CurrentRow.Cells[6].Value != null || Convert.ToString(GrdGRN.CurrentRow.Cells[6].Value) != "")
                        {
                            GrdGRN.CurrentRow.Cells[0].ReadOnly = false;
                        }
                        else
                        {
                            GrdGRN.CurrentRow.Cells[0].ReadOnly = true;
                        }
                    }
                    else
                    {
                        GrdGRN.CurrentRow.Cells[6].ReadOnly = true;
                        GrdGRN.CurrentRow.Cells[7].ReadOnly = true;
                        GrdGRN.CurrentRow.Cells[8].ReadOnly = true;
                        GrdGRN.CurrentRow.Cells[9].ReadOnly = true;
                        GrdGRN.CurrentRow.Cells[10].ReadOnly = true;
                    }
                }
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBill.CurrentCell.ColumnIndex == 0)
                {
                    // LblBillHelp.Visible = true;
                }
                if (GrdBill.RowCount > 1)
                {
                    LblRowDel2.Visible = true;
                }
                else
                {
                    LblRowDel2.Visible = false;
                }
                LblRowIns2.Visible = true;
                //if (CmbGRN.Text == "Without GRN")
                //{
                //    GrdBill.CurrentRow.Cells[0].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[1].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[2].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[3].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[4].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[5].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[6].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[7].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[8].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[9].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[10].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[11].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[12].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[13].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[14].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[15].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[16].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[17].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[18].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[19].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[20].ReadOnly = false;
                //}
                //else
                //{
                //    GrdBill.CurrentRow.Cells[0].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[1].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[2].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[3].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[4].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[5].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[6].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[7].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[8].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[9].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[10].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[11].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[12].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[13].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[14].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[15].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[16].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[17].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[18].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[19].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[20].ReadOnly = true;
                //}
                //  GridCalculate();
                //  SubTotal();
                //if (CmbPurBillType.Text == "Dealer")
                //{
                //    GrdBill.CurrentRow.Cells[7].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[9].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[11].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[13].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[17].ReadOnly = false;
                //    TxtDiscountAmt.ReadOnly = false;
                //    TxtPackingForwardingAmt.ReadOnly = false;
                //    TxtSerTaxAmt.ReadOnly = false;
                //    TxtCessAmt.ReadOnly = false;
                //    TxtShCessAmt.ReadOnly = false;
                //    TxtSTAmt.ReadOnly = false;
                //}
                //else
                //{
                //    GrdBill.CurrentRow.Cells[7].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[9].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[11].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[13].ReadOnly = true;
                //    GrdBill.CurrentRow.Cells[17].ReadOnly = true;
                //    TxtDiscountAmt.ReadOnly = true;
                //    TxtSerTaxAmt.ReadOnly = true;
                //    TxtPackingForwardingAmt.ReadOnly = true;
                //    TxtCessAmt.ReadOnly = true;
                //    TxtShCessAmt.ReadOnly = true;
                //    TxtSTAmt.ReadOnly = true;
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

        private void GrdBill_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //LblBillHelp.Visible = false;
                if (GrdBill.CurrentCell.ColumnIndex == 0)
                {
                    //LblHelp1.Visible = false;
                }
                if (GrdBill.RowCount > 1)
                {
                    LblRowDel2.Visible = true;
                }
                else
                {
                    LblRowDel2.Visible = false;
                }
                LblRowIns2.Visible = true;
                // GridCalculate();
                // SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGRN_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                if (GrdGRN.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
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
            if (TxtOcAmt.Text == "") TxtOcAmt.Text = "0.00";
            if (TxtOtherCharge.Text == "") TxtOtherCharge.Text = "0.00";
            if (TxtTotTax.Text == "") TxtTotTax.Text = "0.00";
            if (TxtTDSPer.Text == "") TxtTDSPer.Text = "0.00";
            if (TxtTDSAmt.Text == "") TxtTDSAmt.Text = "0.00";
            if (txtBillDiffAmt.Text == "") txtBillDiffAmt.Text = "0.00";
            if (TxtBillAmt.Text == "") TxtBillAmt.Text = "0.00";
            if (TxtSCAmt.Text == "") TxtSCAmt.Text = "0.00";
            if (TxtOcAmt.Text == "") TxtOcAmt.Text = "0.00";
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
            if (txtProvisions.Text == "") txtProvisions.Text = "0.00";
            if (txtOtherValue.Text == "") txtOtherValue.Text = "0.00";
            if (txtReimbursement.Text == "") txtReimbursement.Text = "0.00";
            if (txtAdditionalAmount.Text == "") txtAdditionalAmount.Text = "0.00";


        }

        public void Zero()
        {
            TxtDiscountPer.Text = "0.00";
            TxtDiscountAmt.Text = "0.00";
            TxtPackingForwardingPercent.Text = "0.00";
            TxtPackingForwardingAmt.Text = "0.00";
            TxtShCessPer.Text = "0.00";
            TxtShCessAmt.Text = "0.00";
            TxtCessPer.Text = "0.00";
            TxtCessAmt.Text = "0.00";
            txtEdPer.Text = "0.00";
            txtEdAmount.Text = "0.00";
            TxtSTPer.Text = "0.00";
            TxtSTAmt.Text = "0.00";
            TxtGrandTot.Text = "0.00";
            TxtNetTot.Text = "0.00";
            TxtRndAmt.Text = "0.00";
            TxtOcAmt.Text = "0.00";
            TxtOtherCharge.Text = "0.00";
            TxtTotTax.Text = "0.00";
            TxtTDSPer.Text = "0.00";
            TxtTDSAmt.Text = "0.00";
            txtBillDiffAmt.Text = "0.00";
            TxtBillAmt.Text = "0.00";
            TxtSCAmt.Text = "0.00";
            TxtOcAmt.Text = "0.00";
            TxtFreight.Text = "0.00";
            TxtTotalCredit.Text = "0.00";
            TxtTotalDebit.Text = "0.00";
            txtOtherValue.Text = "0.00";
            txtProvisions.Text = "0.00";
            txtReimbursement.Text = "0.00";
            txtAdditionalAmount.Text = "0.00";

        }

        private void GridCalculateNetTotal()
        {
            if (StrAction != "View")
            {
                //   Digit();
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                //for (int i = 0; i < GrdBill.RowCount - 1; i++)
                //{
                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells[6].Value) >= 0.00)
                //    {
                //        Double DisPer = Convert.ToDouble(GrdBill.Rows[i].Cells[6].Value);
                //        Double DisAmt = DisPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value) == STCOM.STRndFormatNo(DisAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value) == 0)
                //        //{
                //            GrdBill.Rows[i].Cells[7].Value = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                //        //}
                //    }

                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) >= 0.00)
                //    {
                //        Double Edper = Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value);
                //        Double Ed = Edper * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) == STCOM.STRndFormatNo(Ed, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) == 0)
                //        //{
                //            GrdBill.Rows[i].Cells[9].Value = STCOM.STRndFormatNo(Ed, 2).ToString();
                //        //}
                //    }
                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value) >= 0.00)
                //    {
                //        Double Cessper = Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value);
                //        Double CessAmt = Cessper * ((Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) == STCOM.STRndFormatNo(CessAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) == 0)
                //        //{
                //            GrdBill.Rows[i].Cells[11].Value = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                //        //}
                //    }

                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells[12].Value) >= 0.00)
                //    {
                //        Double SHper = Convert.ToDouble(GrdBill.Rows[i].Cells[12].Value);
                //        Double ShAmt = SHper * (Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) == STCOM.STRndFormatNo(ShAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) == 0)
                //        //{
                //            GrdBill.Rows[i].Cells[13].Value = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                //        //}
                //    }
                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value) >= 0.00)
                //    {
                //        Double TaxPer = Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value);
                //        Double TaxAmt = TaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) == STCOM.STRndFormatNo(TaxAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) == 0)
                //        //{
                //            GrdBill.Rows[i].Cells[17].Value = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                //        //}
                //    }

                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value) >= 0.00)
                //    {
                //        Double SerTaxPer = Convert.ToDouble(GrdBill.Rows[0].Cells[18].Value);
                //        Double SerTaxAmt = SerTaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                //        GrdBill.Rows[i].Cells[19].Value = STCOM.STRndFormatNo(SerTaxAmt, 2).ToString();
                //    }
                //}
                Double NetAmt, TotTax;
                if (TxtOtherCharge.Text == "")
                {
                    TxtOtherCharge.Text = "0.00";
                }

                if (TxtOcAmt.Text == "")
                {
                    TxtOcAmt.Text = "0.00";
                }
                NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                TxtNetTot.Text = NetAmt.ToString();
                TxtRndAmt.Text = NetAmt.ToString();
                //TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                //TxtTotTax.Text = TotTax.ToString();
                //}
            }
        }

        private void CalculateNetTotal()
        {
            Double NetAmt = 0.00, TotTax = 0.00, Taxable_Service_Value = 0.00;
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

                //TxtTDSPer.Text = "0.00";
                //TxtTDSAmt.Text = "0.00";
                //TxtSCAmt.Text = "0.00";
                //TxtFreight.Text = "0.00";
                //TxtOtherCharge.Text = "0.00";
                //TxtTotTax.Text = "0.00";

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
                    Double SerTaxAmt = 0, SerShAmt = 0, SerCessAmt = 0;
                    if (txtSerTaxPer.Text != "0.00")
                    {
                        float SerTaxper = float.Parse(txtSerTaxPer.Text);
                        if (txtServiceTaxApplicable.Text == "YES")
                        {
                            Taxable_Service_Value = Convert.ToDouble(txtProviderValue.Text);//(Convert.ToDouble(txtProviderValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                            SerTaxAmt = SerTaxper * (Taxable_Service_Value / 100);
                        }
                        else
                        {
                            //SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtServiceValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            if (txtProviderValue.Text == "") txtProviderValue.Text = "0.0";
                            if (Convert.ToDouble(txtProviderValue.Text) > 0)
                            {
                                Taxable_Service_Value = Convert.ToDouble(txtProviderValue.Text);
                            }
                            else
                            {
                                Taxable_Service_Value = (Convert.ToDouble(txtServiceValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                            }
                            SerTaxAmt = SerTaxper * (Taxable_Service_Value / 100);
                        }
                    }
                    if (txtSerCessPer.Text != "0.00")
                    {
                        float SerCessper = float.Parse(txtSerCessPer.Text);
                        SerCessAmt = SerCessper * (Taxable_Service_Value / 100);
                    }

                    if (txtSerShCessPer.Text != "0.00")
                    {
                        float SerSHper = float.Parse(txtSerShCessPer.Text);
                        SerShAmt = SerSHper * (Taxable_Service_Value / 100);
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

                    if (Convert.ToDouble(txtSerTaxAmount.Text) > 0)
                    {
                        txtServiceTaxAmt.Text = (Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)).ToString();
                    }
                    else
                    {
                        txtServiceTaxAmt.Text = "0.00";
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

                    if ((cmbSeriveType.Text == "TRANSPORTATION") || (cmbSeriveType.Text == "FREIGHT (S.T PAYABLE BY TRANSPORTER)") || (cmbSeriveType.Text == "FREIGHT (S.T 100% PROVIDER)"))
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
                    if (Convert.ToDouble(txtOtherValue.Text) > 0)
                    {
                        txtOthers.Text = Convert.ToDouble(txtOtherValue.Text).ToString();
                    }
                   /* if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                    {
                        cmbtds.Text = "NO";
                    }
                    if (Convert.ToDouble(txtServiceValue.Text) > 0)
                    {
                        cmbtds.Text = "YES";
                    }*/


                    txtTdsValue.Text = ((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)).ToString();

                    //txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - (Convert.ToDouble(txtTds30kvalue.Text) + Convert.ToDouble(txtTdsAdvance.Text) + Convert.ToDouble(txttransporter.Text) + Convert.ToDouble(txtMaterial.Text) + Convert.ToDouble(txtOthers.Text) + Convert.ToDouble(txtProvisions.Text) + Convert.ToDouble(txtReimbursement.Text) + Convert.ToDouble(txtServiceTaxAmt.Text))).ToString();

                    //if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txttransporter.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txttransporter.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtMaterial.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtMaterial.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtOthers.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtOthers.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtProvisions.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtProvisions.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtReimbursement.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                    //}

                    if ((TxtTDSPer.Text != "0.00") && (TxtTDSPer.Text != ""))
                    {
                        //if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                        //{
                        if (ChkTdsWithoutservice.Checked == true)
                        {
                            txtServiceTaxAmt.Text = (Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)).ToString();
                            //TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - (Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text))) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                            // TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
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
                    NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text)) - Convert.ToDouble(TxtDiscountAmt.Text);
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
                    TxtNetTot.Text = NetAmt.ToString();
                    TotTax = Convert.ToDouble(TxtTotTax.Text);//(Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text));
                    //TxtTotTax.Text = TotTax.ToString();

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
                        TxtTotTax.Text = TotTax.ToString();
                    }
                    else
                    {
                        TxtTotTax.Text = TotTax.ToString();
                    }

                }
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbGRN.SelectedIndex < 0 | CmbPartyType.SelectedIndex < 0)
                {
                    MessageBox.Show("select GRN and Party Type");
                }
                else
                {
                    dt = BL.SelectExpenseJournal("", "BtnProcess", "", "", "", "");
                    //for (int i = 0; i < GrdGRN.Rows.Count - 1; i++)
                    //{
                    //    if (Convert.ToInt16(GrdGRN.Rows[i].Cells[0].Value) == 1)
                    //    {
                    //        DataTable dtp = new DataTable();
                    //        dtp = BL.PurchBillIns(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, Convert.ToString(GrdGRN.Rows[i].Cells[6].Value), Convert.ToString(GrdGRN.Rows[i].Cells[8].Value),
                    //            Convert.ToString(GrdGRN.Rows[i].Cells[10].Value), Convert.ToInt16(i + 1), Convert.ToString(GrdGRN.Rows[i].Cells[1].Value));
                    //    }
                    //}
                    DataTable dtp = new DataTable();
                    DataTable dtp1 = new DataTable();
                    DataRow Ver = null;
                    dtp.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                    dtp.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    dtp.Columns.Add(new DataColumn("RecQty", typeof(string)));
                    dtp.Columns.Add(new DataColumn("Rate", typeof(string)));
                    dtp.Columns.Add(new DataColumn("GRNNo", typeof(string)));
                    for (int i = 0; i < GrdGRN.Rows.Count - 1; i++)
                    {
                        if (Convert.ToInt16(GrdGRN.Rows[i].Cells[0].Value) == 1)
                        {
                            Ver = dtp.NewRow();
                            Ver["VoucherNo"] = Convert.ToString(TxtVoucherNo.Text + "/" + TxtAccountYear.Text);
                            Ver["ItemCode"] = Convert.ToString(GrdGRN.Rows[i].Cells[6].Value);
                            Ver["RecQty"] = Convert.ToString(GrdGRN.Rows[i].Cells[8].Value);
                            Ver["Rate"] = Convert.ToString(GrdGRN.Rows[i].Cells[10].Value);
                            Ver["GRNNo"] = Convert.ToString(GrdGRN.Rows[i].Cells[1].Value);

                            dtp.Rows.Add(Ver);
                            dtp1 = dtp;

                            //dtp = BL.PurchBillIns(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, Convert.ToString(GrdGRN.Rows[i].Cells[6].Value), Convert.ToString(GrdGRN.Rows[i].Cells[8].Value),
                            //    Convert.ToString(GrdGRN.Rows[i].Cells[10].Value), Convert.ToInt16(i + 1), Convert.ToString(GrdGRN.Rows[i].Cells[1].Value));
                        }
                    }
                    BL.PurchBillIns(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "", "", "", 1, "", dtp1);

                    DataTable dtcal = new DataTable();
                    dtcal = BL.SelectMatCalc();
                    if (dtcal.Rows.Count > 0)
                    {
                        GrdBill.Rows.Clear();
                        for (int i = 0; i < dtcal.Rows.Count; i++)
                        {
                            GrdBill.Rows.Add();
                            GrdBill.Rows[i].Cells[0].Value = dtcal.Rows[i]["MatCode"].ToString();
                            GrdBill.Rows[i].Cells[1].Value = dtcal.Rows[i]["MatName"].ToString();
                            GrdBill.Rows[i].Cells[2].Value = dtcal.Rows[i]["Qty"].ToString();
                            GrdBill.Rows[i].Cells[3].Value = dtcal.Rows[i]["Rate"].ToString();

                            double poRate, PoQty, DiffAmt;
                            poRate = 0; PoQty = 0; DiffAmt = 0;
                            poRate = Convert.ToDouble(SW.SWGet_Name("Rate", "Tbl_MatBillGrn", "MatCode", Convert.ToString(GrdBill.Rows[i].Cells[0].Value)));
                            PoQty = Convert.ToDouble(SW.SWGet_Name("RecQty", "Tbl_MatBillGrn", "MatCode", Convert.ToString(GrdBill.Rows[i].Cells[0].Value)));
                            DiffAmt = PoQty * poRate;
                            GrdBill.Rows[i].Cells[5].Value = DiffAmt.ToString();
                        }
                    }
                }
                MessageBox.Show("Process Completed", SW.strCompanyName);
                //  GridCalculate();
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

        private void TxtDiscountPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtDiscountPer.Text), e);
                if (TxtDiscountPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtDiscountPer.Text)))
                    {
                        TxtDiscountPer.Text = "";
                        TxtDiscountPer.Text = "";
                        TxtDiscountPer.Focus();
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


        private void TxtSerTaxPer_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSerTaxPer_Validated(object sender, EventArgs e)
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

        private void TxtSerTaxAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                //CalculateNetTotalWOPer();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotalWOPer();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotalWOPer();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotalWOPer();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPartyType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtPartyCode.Clear();
            //    TxtPartyName.Clear();
            //    GrdGRN.Rows.Clear();
            //    GrdBill.Rows.Clear();
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void ChkRndAmt_Click(object sender, EventArgs e)
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                Double NetAmt;
                NetAmt = Convert.ToDouble(TxtNetTot.Text);
                if (ChkRndAmt.Checked == true)
                {
                    TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                }
                else
                {
                    TxtRndAmt.Text = NetAmt.ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRoundTax_Click(object sender, EventArgs e)
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                Double TaxAmt, TaxTot;
                TaxTot = Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                if (ChkRoundTax.Checked == true)
                {
                    TxtTotTax.Text = TxtTotTax.Text;
                }
                else
                {
                    TaxTot = Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                    TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                    TxtTotTax.Text = TxtTotTax.Text;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscountAmt_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtDiscountAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (CmbPurBillType.Text == "Dealer")
                //{
                SW.SWNumeric(TxtDiscountAmt.Text, e);
                //}
                //else
                //{
                //    e.Handled = true;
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

        private void TxtSerTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (CmbPurBillType.Text == "Dealer")
                //{
                //    txtEdAmount.ReadOnly = false;
                //}
                //else
                //{
                //    txtEdAmount.ReadOnly = true;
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

        private void TxtSerTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(txtSerTaxAmount.Text, e);
                }
                else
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

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    TxtCessAmt.ReadOnly = false;
                }
                else
                {
                    TxtCessAmt.ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(TxtCessAmt.Text, e);
                }
                else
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

        private void TxtShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    TxtShCessAmt.ReadOnly = false;
                }
                else
                {
                    TxtShCessAmt.ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(TxtShCessAmt.Text, e);
                }
                else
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

        private void TxtSTAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    TxtSTAmt.ReadOnly = false;
                }
                else
                {
                    TxtSTAmt.ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(TxtSTAmt.Text, e);
                }
                else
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

        private void GridCalculate()
        {
            Double _GridAmount, GrdDisAmt, GrdEdAmt, GrdCesAmt, GrdShAmt, GrdTaxAmt, GrdOCharAmt, GrdSerTaxAmt;
            Double _Qty, _Rate, _Amount, _TotAmt, TotDisAmt, TotEDAmt, TotCessAmt, TotSHAmt, TotOthChar, TotTaxAmt, TotSerTaxAmt;
            _TotAmt = 0; TotDisAmt = 0; GrdDisAmt = 0; GrdEdAmt = 0; GrdCesAmt = 0; GrdTaxAmt = 0; GrdOCharAmt = 0;
            GrdSerTaxAmt = 0; GrdShAmt = 0; TotEDAmt = 0; TotCessAmt = 0; TotSHAmt = 0; TotOthChar = 0; TotTaxAmt = 0;
            TotSerTaxAmt = 0;
            Double DisPer = 0, EdPer = 0, CessPer = 0, ShPer = 0, TaxPer = 0;
            String VatType = "";
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value);
                _Rate = Convert.ToDouble(GrdBill.Rows[i].Cells[3].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdBill.Rows[i].Cells[4].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);
                _TotAmt = _TotAmt + _GridAmount;
            }

            TotDisAmt = GrdDisAmt;
            TotEDAmt = GrdEdAmt;
            TotCessAmt = GrdCesAmt;
            TotSHAmt = GrdShAmt;
            TotOthChar = GrdOCharAmt;
            TotSerTaxAmt = GrdSerTaxAmt;
            TotTaxAmt = GrdTaxAmt;
            TotSerTaxAmt = GrdSerTaxAmt;
            TotSerTaxAmt = GrdEdAmt;
            TxtDiscountPer.Text = DisPer.ToString();
            txtEdPer.Text = EdPer.ToString();
            TxtCessPer.Text = CessPer.ToString();
            TxtShCessPer.Text = ShPer.ToString();
            TxtSTPer.Text = TaxPer.ToString();
            CmbSTType.Text = VatType.ToString();


            TxtGrandTot.Text = _TotAmt.ToString();
            TxtNetTot.Text = _TotAmt.ToString();

            TxtDiscountAmt.Text = TotDisAmt.ToString();
            TxtCessAmt.Text = TotCessAmt.ToString();
            TxtShCessAmt.Text = TotSHAmt.ToString();
            TxtSTAmt.Text = TotTaxAmt.ToString();
            if (TotOthChar > 0)
            {
                TxtOtherCharge.Text = TotOthChar.ToString();
            }
            txtEdAmount.Text = TotSerTaxAmt.ToString();
            txtEdAmount.Text = TotEDAmt.ToString();

            if (TxtOcAmt.Text != "")
            {
                if (TxtGrandTot.Text != "")
                {
                    if (TxtOcAmt.Text != "")
                    {
                        Double grdTotal = Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtOcAmt.Text);
                        TxtGrandTot.Text = grdTotal.ToString();
                    }
                }
            }
            //  GridCalculateNetTotal();
            CalculateNetTotal();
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

        private void TxtDiscountPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDiscountPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtDiscountPer.Text)))
                    {
                        TxtDiscountPer.Text = "";
                        TxtDiscountPer.Text = "";
                        TxtDiscountPer.Focus();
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

        private void CmbGRN_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbGRN_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbPartyType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbPartyType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbBillType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbBillType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbSTType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbSTType_KeyPress(object sender, KeyPressEventArgs e)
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
                        txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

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

        private void TxtBillAmt_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillAmt.Text != "")
                {
                    double BillAmt, BillDiffAmt, DiffAmt;
                    BillAmt = 0; BillDiffAmt = 0; DiffAmt = 0;
                    DiffAmt = Convert.ToDouble(TxtRndAmt.Text);

                    BillAmt = Convert.ToDouble(TxtBillAmt.Text);
                    BillDiffAmt = (BillAmt - DiffAmt);
                    txtBillDiffAmt.Text = BillDiffAmt.ToString();
                }
                BillAmount();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbGRN_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                CmbPartyType.Text = "";
                GrdGRN.Rows.Clear();
                GrdBill.Rows.Clear();
                TxtPartyCode.Clear();
                TxtPartyName.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtBillAmt.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtBillDate.Text.Length < 10)
                {
                    SW.IsDate(TxtBillDate.Text);
                    TxtBillDate.Clear();
                }
                else if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtVoucherDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Voucher Date") == false)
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

        private void GrdGRN_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdGRN, 0, 13);
                }
                if ((int)e.KeyCode == (int)Keys.F1)
                {
                    //if (CmbGRN.Text == "Without GRN")
                    //{
                    //    if (GrdGRN.CurrentCell.ColumnIndex == 6)
                    //    {
                    //        Callsearch("Material");
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournal");
                    //        FrmV.Show(this);
                    //    }
                    //    else
                    //    {
                    //        e.SuppressKeyPress = false;
                    //    }
                    //}
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdGRN.RowCount > 1)
                    {
                        SW.STRowDelete(GrdGRN);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdGRN.Rows.Insert(GrdGRN.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdGRN);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOcAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOcAmt.Text != "")
                {
                    if (TxtGrandTot.Text != "")
                    {
                        // GridCalculate();                        
                        CalculateNetTotal();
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

        private void TxtOcAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtOcAmt.Text), e);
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

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBill, 0, 13);
                }
                if ((int)e.KeyCode == (int)Keys.F1)
                {
                    if (CmbGRN.Text == "Without GRN")
                    {
                        if (GrdBill.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBill");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdBill.RowCount > 1)
                    {
                        SW.STRowDelete(GrdBill);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBill.Rows.Insert(GrdBill.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdBill);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BillAmount()
        {
            Double RndAmt, BillAmt;
            RndAmt = 0; BillAmt = 0;
            //bool strFlag = true;
            if (TxtBillAmt.Text != "")
            {
                RndAmt = Convert.ToDouble(TxtRndAmt.Text);
                BillAmt = Convert.ToDouble(TxtBillAmt.Text);
                if (BillAmt != RndAmt)
                {
                    if (MessageBox.Show("Round Amount does Not Match the Actual Bill Amount Do You Want Proceed Anyway?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        //strFlag = true;
                    }
                    else
                    {
                        //strFlag = false;
                    }
                }
            }
        }

        private void TxtOcAmt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtOcAmt.Text != "")
                {
                    if (TxtGrandTot.Text != "")
                    {
                        // GridCalculate();                       
                        CalculateNetTotal();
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

        private void TxtOtherCharge_TextChanged(object sender, EventArgs e)
        {
            try
            {

                Digit();
                if (txtServiceValue.Text != "")
                {
                    TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(txtOtherValue.Text)).ToString();
                }

                CalculateNetTotal();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGRN_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGRN);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBill);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdGRN.Rows.Clear();
                GrdBill.Rows.Clear();

                if (StrAction == "Save")
                {
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "")
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_ExpenseJournalHt", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                }
                else
                {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_ExpenseJournalHt", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_ExpenseJournalHt", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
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

        private void GrdGRN_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (CmbGRN.Text == "Without GRN")
                //{
                //    if (GrdGRN.CurrentCell.ColumnIndex == 6)
                //    {
                //        Callsearch("Material");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBill");
                //        FrmV.Show(this);
                //    }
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

        private void CmbPurBillType_SelectedIndexChanged(object sender, EventArgs e)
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

        private void CmbPurBillType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbPurBillType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSCAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSCAmt.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRndAmt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillAmt.Text != "" && TxtRndAmt.Text != "")
                {
                    double BillAmt, BillDiffAmt, DiffAmt;
                    BillAmt = 0; BillDiffAmt = 0; DiffAmt = 0;
                    DiffAmt = Convert.ToDouble(TxtRndAmt.Text);

                    BillAmt = Convert.ToDouble(TxtBillAmt.Text);
                    BillDiffAmt = (BillAmt - DiffAmt);
                    txtBillDiffAmt.Text = BillDiffAmt.ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCAmt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCAmt.Text != "")
                {
                    CalculateNetTotal();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOcAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtOcAmt.Text != "")
                {
                    if (TxtGrandTot.Text != "")
                    {
                        //GridCalculate();                       
                        CalculateNetTotal();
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

        private void TxtOcAmt_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtOcAmt.Text != "")
                {
                    if (TxtGrandTot.Text != "")
                    {
                        //  GridCalculate();                        
                        CalculateNetTotal();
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

        private void CalculateNetTotalWOPer()
        {
            Double NetAmt = 0.00, TotTax;
            if (StrAction != "View")
            {
                //Digit();

                if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                    {
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        TxtNetTot.Text = NetAmt.ToString();
                    }
                    else if (CmbPurBillType.Text == "1st Stage Dealer")
                    {
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        TxtNetTot.Text = NetAmt.ToString();
                    }
                    else if (CmbPurBillType.Text == "2nd Stage Dealer")
                    {
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        TxtNetTot.Text = NetAmt.ToString();
                    }

                    TxtNetTot.Text = NetAmt.ToString();
                    TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                    TxtTotTax.Text = TxtTotTax.Text;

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
                        TxtTotTax.Text = TxtTotTax.Text;
                    }
                    else
                    {
                        TxtTotTax.Text =  TxtTotTax.Text ;
                    }
                }
            }
        }

        private void ChkTDSRnd_Click(object sender, EventArgs e)
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (ChkTDSRnd.Checked == true)
                {
                    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                    {
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                    }
                    else if (CmbPurBillType.Text == "1st Stage Dealer")
                    {
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                    }
                    else if (CmbPurBillType.Text == "2nd Stage Dealer")
                    {
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                    }
                    TxtTDSAmt.Text = STCOM.STRndFormatNo(Convert.ToDouble(TxtTDSAmt.Text), 0).ToString();
                }
                else
                {
                    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                    {
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                    }
                    else if (CmbPurBillType.Text == "1st Stage Dealer")
                    {
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                    }
                    else if (CmbPurBillType.Text == "2nd Stage Dealer")
                    {
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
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

        private void FrmExpenseJournal_Load(object sender, EventArgs e)
        {
            DateTime a;
            try
            {
                ChkRoundServiceTax.Checked = true;
                SW.SWFormColor(this);
                SW.SWGridColor(GrdGRN);
                SW.SWGridColor(GrdBill);
                SW.SWGridColor(GrdAccount);
                SW.SWGridColor(GrdPurchaseBill);
                SW.SWRowHeaderNo(GrdGRN);
                SW.SWRowHeaderNo(GrdBill);
                SW.SWRowHeaderNo(GrdPurchaseBill);
                SW.SWGridColor(GrdService);
                SW.SWRowHeaderNo(GrdService);
                SW.SetFunctionalrights("Accounts", "Expense Journal GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("");
                TxtPartyName.Focus();
                DTP1.Enabled = true;
                PnlCostCenter.Visible = false;
                TxtLocationCode.Focus();

                Digit();

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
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
                GrdAccount.Rows[0].Cells[0].Value = "BY";

                DtData4 = new DataTable();
                DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCentreCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCentreName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));

                dtDataBill = new DataTable();
                dtDataBill.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                dtDataBill.Columns.Add(new DataColumn("AgainstRef", typeof(string)));
                dtDataBill.Columns.Add(new DataColumn("BillNo", typeof(string)));
                dtDataBill.Columns.Add(new DataColumn("BillDate", typeof(string)));
                dtDataBill.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                dtDataBill.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));


                DtAccountDetGST.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtAccountDetGST.Columns.Add(new DataColumn("AccountNAme", typeof(string)));
                DtAccountDetGST.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtAccountDetGST.Columns.Add(new DataColumn("Debit", typeof(double)));



                GrdBills.Columns[2].DefaultCellStyle.Format = "dd/MM/yyyy";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmExpenseJournal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmExpenseJournal_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Expense Journal GST");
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
        private bool fnCheckTds()
        {
            if (Convert.ToDouble(txtServiceValue.Text) > 0)
            {
                if (cmbtds.Text != "")
                {
                    if (cmbtds.Text == "NO")
                    {
                        if ((Convert.ToDouble(txtTds30kvalue.Text) == 0) && (Convert.ToDouble(txtTdsAdvance.Text) == 0) && (Convert.ToDouble(txttransporter.Text) == 0) && (Convert.ToDouble(txtMaterial.Text) == 0) && (Convert.ToDouble(txtServiceTaxAmt.Text) == 0) && (Convert.ToDouble(txtOthers.Text) == 0))
                        {
                            return false;
                        }
                        else
                        {
                            return true;
                        }
                    }
                    else
                    {
                        return true;
                    }
                }
                else
                    return false;
            }
            else
                return true;
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                string strBillReference = SW.SWGet_Name("billreference", "Tbl_Account", "AccCode", TxtPartyCode.Text);
                if (strBillReference == "YES")
                {

                    if (dtDataBill.Rows.Count == 0)
                    {
                        MessageBox.Show("Bill Reference Should Not be Empty ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    else
                    {
                        double Amount = 0, partyamount = 0;
                        int intCount = dtDataBill.Rows.Count;

                        for (int k = 0; k < GrdAccount.Rows.Count; k++)
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[k].Cells[0].Value)))
                            {
                                if (GrdAccount.Rows[k].Cells[0].Value.ToString() == "TO" && GrdAccount.Rows[k].Cells[1].Value.ToString() == TxtPartyCode.Text)
                                {
                                    partyamount = partyamount + Convert.ToDouble(GrdAccount.Rows[k].Cells[4].Value);
                                }
                            }
                        }

                        for (int i = 0; i < intCount; i++)
                        {
                            if ((dtDataBill.Rows[i][4].ToString() != null))
                            {
                                string TDS = "";
                                if (dtDataBill.Rows[i][2].ToString().Length > 2)
                                {
                                    TDS = dtDataBill.Rows[i][2].ToString().Substring(0, 3);
                                }
                                if (TDS.ToUpper() != "TDS")
                                {
                                    Amount = Amount + Convert.ToDouble(dtDataBill.Rows[i][4].ToString());
                                }
                            }
                        }
                        //if (Convert.ToDouble(TxtRndAmt.Text) != Amount)
                        if (Math.Round(partyamount, 2) != Math.Round(Amount, 2))
                        {
                            MessageBox.Show("Bill Reference Amount Mismatch", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }
                }
                if (fnCheckTds() == false)
                {
                    MessageBox.Show("Enter TDS Reason Value", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                //if (Convert.ToDouble(TxtSubTotal.Text) > 0)
                //{
                //    if (txtExciseTaxName.Text == "")
                //    {
                //        MessageBox.Show("Enter Excise Tax Details", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        return;
                //    }
                //    if (txtSaleTaxName.Text == "")
                //    {
                //        MessageBox.Show("Enter Sales Tax Details", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        return;
                //    }
                //}
                //if (Convert.ToDouble(txtServiceValue.Text) > 0)
                //{
                //    if (txtServicetaxDescription.Text == "")
                //    {
                //        MessageBox.Show("Enter Service Tax Details", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        return;
                //    }
                //}

                for (int i = 0; i < GrdAccount.Rows.Count - 1; i++)
                {
                    if (GrdAccount.Rows[i].Cells[0].Value.ToString() == "BY")
                    {
                        DataTable dts = new DataTable();
                        dts = BL.SelectExpenseJournal(GrdAccount.Rows[i].Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "");
                        if (dts.Rows.Count > 0)
                        {
                            DataSet DsView = new DataSet();
                            DataTable dt4 = new DataTable();
                            dt4 = DtData4.Copy();
                            DsView.Tables.Clear();
                            DsView.Tables.Add(dt4.Copy());
                            DataView dv = DsView.Tables[0].DefaultView;
                            dv.RowFilter = "AccCode='" + GrdAccount.Rows[i].Cells[1].Value.ToString() + "'";
                            DataTable dtNewTable = new DataTable();
                            dtNewTable = dv.ToTable();
                            if (dtNewTable.Rows.Count == 0)
                            {
                                MessageBox.Show("Cost Center Should Not be Empty for :" + GrdAccount.Rows[i].Cells[1].Value, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return;
                            }
                        }

                    }

                }

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    if (TxtVoucherNo.Text == "")
                    {
                        MessageBox.Show("Voucher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtVoucherNo.Focus();
                    }
                    else
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdService))
                            {
                                if (SW.SWGridValidate(GrdGRN))
                                {
                                    if (SW.SWGridValidate(GrdBill))
                                    {
                                        if (SW.SWGridValidate(GrdAccount))
                                        {
                                            if (SW.ChkRepeatData("Tbl_ExpenseJournalHt", "VoucherNo", TxtVoucherNo.Text + "/" + TxtAccountYear.Text))
                                            {
                                                if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                                if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                                if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                                {
                                                    MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                                    return;
                                                }
                                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                {
                                                    ChangeRecord(StrAction);
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (TxtVoucherNo.Text != "")
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdService))
                            {
                                if (SW.SWGridValidate(GrdGRN))
                                {
                                    if (SW.SWGridValidate(GrdBill))
                                    {
                                        SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                                        //Double TaxAmt, TaxTot;
                                        //TaxTot = Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                        //TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                                        //if (ChkRoundTax.Checked == true)
                                        //{
                                        //    TxtTotTax.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                                        //}
                                        //else
                                        //{
                                        //    TaxTot = Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                        //    TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                                        //    TxtTotTax.Text = TaxTot.ToString();
                                        //}
                                        //if (ChkTDSRnd.Checked == true)
                                        //{
                                        //    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                                        //    {
                                        //        if (ChkTdsWithoutservice.Checked == true)
                                        //        {
                                        //            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //        }
                                        //        else
                                        //        {
                                        //            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //        }
                                        //    }
                                        //    else if (CmbPurBillType.Text == "1st Stage Dealer")
                                        //    {
                                        //        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //    }
                                        //    else if (CmbPurBillType.Text == "2nd Stage Dealer")
                                        //    {
                                        //        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //    }
                                        //    TxtTDSAmt.Text = STCOM.STRndFormatNo(Convert.ToDouble(TxtTDSAmt.Text), 0).ToString();
                                        //}
                                        //else
                                        //{
                                        //    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                                        //    {
                                        //        if (ChkTdsWithoutservice.Checked == true)
                                        //        {
                                        //            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //        }
                                        //        else
                                        //        {
                                        //            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //        }
                                        //    }
                                        //    else if (CmbPurBillType.Text == "1st Stage Dealer")
                                        //    {
                                        //        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //    }
                                        //    else if (CmbPurBillType.Text == "2nd Stage Dealer")
                                        //    {
                                        //        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        //    }
                                        //}
                                        //if (ChkRndED.Checked == true)
                                        //{
                                        //    txtEdAmount.Text = SW.STRndFormatNo(Convert.ToDouble(txtEdAmount.Text), 0).ToString();
                                        //    TxtCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtCessAmt.Text), 0).ToString();
                                        //    TxtShCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtShCessAmt.Text), 0).ToString();
                                        //    TxtSTAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtSTAmt.Text), 0).ToString();
                                        //    TxtDiscountAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtDiscountAmt.Text), 0).ToString();
                                        //    TxtPackingForwardingAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtPackingForwardingAmt.Text), 0).ToString();
                                        //}
                                        if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                        if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                        if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                        {
                                            MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                            return;
                                        }
                                        if (MdlAuto.AccountEditable == 0)
                                        {
                                            if (ChkMovedBills(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "AJ") == false)
                                            {
                                                return;
                                            }
                                            else
                                            {
                                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                {
                                                    ChangeRecord(StrAction);
                                                    return;
                                                }
                                            }
                                        }
                                        else if (MdlAuto.AccountEditable == 1)
                                        {
                                            if (StrAction == "Update")
                                            {
                                                if (ChkMovedBills(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "AJ") == false)
                                                {
                                                    if (PNetTotal != Convert.ToDouble(TxtNetTot.Text))
                                                    {
                                                        MessageBox.Show("Net Amount " + MdlAuto.Msgdata, SW.strCompanyName);
                                                        return;
                                                    }

                                                    if (MessageBox.Show("you try to " + StrAction + " Already Moved details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                    {
                                                        ChangeRecord(StrAction);
                                                        return;
                                                    }
                                                    else
                                                    {
                                                        return;
                                                    }
                                                }
                                                else
                                                {
                                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                    {
                                                        ChangeRecord(StrAction);
                                                        return;
                                                    }
                                                    else
                                                    {
                                                        return;
                                                    }
                                                }

                                            }
                                        }
                                        else if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                                        {
                                            if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                                            {
                                                if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                                {
                                                    if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                                    {
                                                        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                                        {
                                                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                            {
                                                                ChangeRecord(StrAction);
                                                            }
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Voucher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtVoucherNo.Focus();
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
                SW.SetFunctionalrights("Accounts", "Expense Journal GST");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    CurrentCell = 0;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    GrdService.Rows.Clear();
                    GrdTaxDetails.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Enabled = true;
                    DtData4.Clear();
                    dtDataBill.Clear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                    CodeGen();
                    Digit();
                    txtMaterial.Text = "0.00";
                    txttransporter.Text = "0.00";
                    txtTdsValue.Text = "0.00";
                    TxtLocationCode.Focus();

                }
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
                txtSLocationName.Clear();
                TxtSVocherNo.Clear();
                TxtSPartyCode.Clear();
                TxtSPartyName.Clear();
                TxtSBillNo.Clear();
                EnterLeave();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void FillGrid(string Load)
        {
            try
            {
                GrdPurchaseBill.Rows.Clear();

                if (Load == "ShowAll")
                {
                    dt = BL.SelectExpenseJournal("", "FillGrid", MdlAuto.StrAccYear, "", "", "");
                }
                else if (Load == "Process")
                {
                    dt = BL.SelectExpenseJournalProcess(TxtSVocherNo.Text, "BtnProcess", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, txtSLocationCode.Text, TxtSPartyCode.Text, TxtSBillNo.Text);
                }
                else
                {
                    dt = BL.SelectExpenseJournal("", "FillGrid1", MdlAuto.StrAccYear, "", "", "");
                }
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdPurchaseBill.Rows.Add();
                        GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[3].Value = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", GrdPurchaseBill.Rows[i].Cells[2].Value.ToString());
                        GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["RoundAmount"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[5].Value = dt.Rows[i]["LocationCode"].ToString();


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
                Callsearch("PurchBill");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtSVocherNo_Enter(object sender, EventArgs e)
        {
            try
            {

                if (TxtSVocherNo.Text == "Press F1 For Help")
                {
                    TxtSVocherNo.Text = "";
                    TxtSVocherNo.ForeColor = Color.Black;
                }
                //SW.VisibleF1Hlp(TxtSVocherNo, LblHelp, 0);
                //TxtFrom.Clear();
                //TxtTo.Clear();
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
                        Callsearch("PurchBill");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                        FrmV.Show(this);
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
                    Callsearch("PurchBill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSVocherNo.Clear();
                }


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
                //LblHelp.Visible = false;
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

        private void TxtSPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtSPartyCode_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(TxtSPartyCode, LblPartyHelp, 0);
                //TxtFrom.Clear();
                //TxtTo.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyCode_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblPartyHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Party");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                        FrmV.Show(this);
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

        private void TxtSPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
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

        private void TxtSPartyCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TbCtrlPurchaseBill_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlPurchaseBill.SelectedTab.Text == "Edit")
                {
                    FillGrid("");
                    SW.SetFunctionalrights("Accounts", "Expense Journal GST");
                    StrAction = "Cancel";
                    SW.SWCntrlsClear(this);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    SW.SWFormButtonStatus(this, "Cancel");
                    EnterLeave();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdGRN.Rows.Clear();
                        GrdBill.Rows.Clear();
                        GrdAccount.Rows.Clear();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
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

        private void TxtOtherCharge_Validated(object sender, EventArgs e)
        {
            try
            {

                Digit();
                if (txtServiceValue.Text != "")
                {
                    TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtOtherCharge.Text)).ToString();
                }

                CalculateNetTotal();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPurchaseBill_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPurchaseBill.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Accounts", "Expense Journal GST");
                        //FrmExpenseJournal_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = false;
                        Digit();
                        string Vouch = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
                        //string[] Vouchno;
                        //Vouchno = Vouch.Split("/".ToCharArray());
                        TxtLocationCode.Text = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
                        TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        //TxtAccountYear.Text = Vouchno[1];
                        TxtVoucherDate.Text = Convert.ToDateTime(GrdPurchaseBill.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayItemDetails("SelectBill", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayAccountDetails("SelectAccount", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayCostCentre(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectCostCentre");
                        DisplayService(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectService");
                        AccountTotalCal();
                        GridCalculate1();
                        SubTotal();
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "EXPENSE JOURNAL");
                        if (DTValue.Rows.Count > 0)
                        {
                            PNetTotal = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PNetTotal = 0;
                        }
                        TbCtrlPurchaseBill.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPurchaseBill.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Accounts", "Expense Journal GST");
                        //FrmExpenseJournal_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_SupplierPaymentDt", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "Supplier Payment") == false)
                        {
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        {
                            if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                            {
                                if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                {
                                    if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                    {
                                        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                        {
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                DeleteDtData = BL.SelectExpenseJournal(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "Delete", "", "", "", "");
                                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "GEJ", "Delete");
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

        private void GrdPurchaseBill_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPurchaseBill);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPurchaseBill_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPurchaseBill);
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
                // LblSDate.Visible = false;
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
                // LblSDate.Visible = false;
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
                // LblSDate.Visible = false;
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
                // LblSDate.Visible = false;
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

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

        private void GrdAccount_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAccount, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if ((int)e.KeyCode == (int)Keys.F1)
                    {
                        if (GrdAccount.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("Account");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdAccount.RowCount > 1)
                    {
                        SW.STRowDelete(GrdAccount);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAccount.Rows.Insert(GrdAccount.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAccount.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void GrdAccount_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdAccount.Columns[e.ColumnIndex].Selected = false;
                            GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                if (GrdAccount.Rows[e.RowIndex].Cells[1].Value != "")
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = "";
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = "";
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                }
                                if (e.RowIndex == 1)
                                {
                                    DtAccountDet.Rows.Clear();
                                    for (int i = 0; i < GrdService.RowCount - 1; i++)
                                    {
                                        string strAccCode = "";
                                        string strAccName = "";
                                        string MainCode = "";
                                        String GSTName = "";
                                        double amount = 0;
                                        DataRow DRow8;



                                        if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[0].Cells[0].Value)))
                                        {
                                            if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[i].Cells[0].Value)))
                                            {

                                                MainCode = Convert.ToString(GrdService.Rows[i].Cells[5].Value);
                                                amount = Convert.ToDouble(GrdService.Rows[i].Cells[4].Value);

                                                int js = 0;
                                                if (LState == VState)
                                                {
                                                    js = 2;
                                                }
                                                else
                                                {
                                                    js = 1;
                                                }
                                                for (int j = 0; j < js; j++)
                                                {

                                                    if (js == 2)
                                                    {

                                                        if (!string.IsNullOrEmpty(MainCode))
                                                        {
                                                            if (j == 0)
                                                            {
                                                                strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                                GSTName = "CGST";
                                                                amount = Convert.ToDouble(GrdService.Rows[i].Cells[8].Value);
                                                            }
                                                            else
                                                            {
                                                                strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                                GSTName = "SGST";
                                                                amount = Convert.ToDouble(GrdService.Rows[i].Cells[10].Value);
                                                            }
                                                        }
                                                        else
                                                        {
                                                            strAccCode = ""; strAccName = ""; amount = 0.00;
                                                        }
                                                    }
                                                    else
                                                    {
                                                        strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode);
                                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                        GSTName = "IGST";
                                                        amount = Convert.ToDouble(GrdService.Rows[i].Cells[12].Value);
                                                    }

                                                    DRow8 = DtAccountDet.NewRow();
                                                    DRow8["ProductCode"] = Convert.ToString(strAccCode);
                                                    DRow8["MainGroup"] = Convert.ToString(GSTName);
                                                    DRow8["AccCode"] = Convert.ToString(strAccCode);
                                                    DRow8["AccName"] = Convert.ToString(strAccName);
                                                    DRow8["Value"] = Convert.ToDouble(amount);
                                                    DtAccountDet.Rows.Add(DRow8);
                                                }
                                            }
                                        }
                                    }
                                    int intCount = 1;
                                    var Results = from row in DtAccountDet.AsEnumerable()
                                                  select row;
                                    DataRow DRow10;
                                    DtAccountDetGST.Rows.Clear();
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }

                                    if (Found.Rows.Count > 0)
                                    {


                                        var newSort = from row in DtAccountDet.AsEnumerable()
                                                      group row by new { AccCode = row.Field<string>("AccCode"), AccName = row.Field<string>("AccName"), MainGroup = row.Field<string>("MainGroup") } into grp
                                                      select new
                                                      {
                                                          AccCode = grp.Key.AccCode,
                                                          AccName = grp.Key.AccName,
                                                          MainGroup = grp.Key.MainGroup,
                                                          Value = grp.Sum(r => r.Field<double>("Value"))
                                                      };
                                        foreach (var Account in newSort)
                                        {
                                            DRow10 = DtAccountDetGST.NewRow();
                                            DRow10["AccountCode"] = Account.AccCode;
                                            DRow10["AccountNAme"] = Account.AccName;
                                            DRow10["Credit"] = "0";
                                            DRow10["Debit"] = Account.Value;
                                            DtAccountDetGST.Rows.Add(DRow10);

                                            intCount = intCount + 1;
                                        }
                                    }
                                    if (DtAccountDetGST.Rows.Count > 0)
                                    {

                                        if (DtAccountDetGST.Rows.Count == 1)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                        }
                                        else if (DtAccountDetGST.Rows.Count == 2)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                        }
                                        else if (DtAccountDetGST.Rows.Count == 3)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                        }
                                        else if (DtAccountDetGST.Rows.Count == 4)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";

                                        }
                                        else if (DtAccountDetGST.Rows.Count == 5)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[1].Value = DtAccountDetGST.Rows[4]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[2].Value = DtAccountDetGST.Rows[4]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[3].Value = DtAccountDetGST.Rows[4]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[4].Value = "0.00";
                                        }
                                        else if (DtAccountDetGST.Rows.Count == 6)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[1].Value = DtAccountDetGST.Rows[4]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[2].Value = DtAccountDetGST.Rows[4]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[3].Value = DtAccountDetGST.Rows[4]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[1].Value = DtAccountDetGST.Rows[5]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[2].Value = DtAccountDetGST.Rows[5]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[3].Value = DtAccountDetGST.Rows[5]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[4].Value = "0.00";
                                        }
                                    }

                                    //if (chkEdEligible.Checked == true)
                                    //{
                                    //    if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                    //    {
                                    //        GrdAccount.Rows[e.RowIndex].Cells[1].Value = txtEdAccCode.Text;
                                    //        GrdAccount.Rows[e.RowIndex].Cells[2].Value = txtEdAccName.Text;
                                    //        GrdAccount.Rows[e.RowIndex].Cells[3].Value = TxtEdAmount.Text;

                                    //        GrdAccount.Rows.Add();
                                    //        GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                    //        GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = txtCessAccCode.Text;
                                    //        GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = txtCessAccName.Text;
                                    //        GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = TxtCessAmt.Text;

                                    //        GrdAccount.Rows.Add();
                                    //        GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                    //        GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = txtShCessAccCode.Text;
                                    //        GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = txtShCessAccName.Text;
                                    //        GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = TxtShCessAmt.Text;
                                    //    }
                                    //}
                                    //if (chkSaleTaxEligible.Checked == true)
                                    //{
                                    //    if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                    //    {
                                    //        GrdAccount.Rows.Add();
                                    //        GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                    //        GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = txtTaxAccCode.Text;
                                    //        GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = txtTaxAccName.Text;
                                    //        GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = TxtSTAmt.Text;

                                    //    }
                                    //}
                                }
                            }

                            //else
                            //{
                            //    MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                            //    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            //}
                        }
                    }
                }


                int count = 0;
                //int count1 = 0;
                count = GrdAccount.Rows.Count;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdAccount.Rows.Count > 1)
            {
                int r = GrdAccount.RowCount;
                allow = Convert.ToString(GrdAccount.Rows[r - 2].Cells[3].Value);
            }
            if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "") && (GrdAccount.CurrentRow.Cells[0].Value != null))
            {
                GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                string status = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                if ((status == "TO") && (GrdAccount.CurrentRow.ToString() == (GrdAccount.RowCount - 2).ToString()))
                {
                    GrdAccount.CurrentRow.Cells[1].Value = TxtPartyCode.Text;
                    GrdAccount.CurrentRow.Cells[2].Value = TxtPartyName.Text;
                    GrdAccount.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
                }
            }
            Double _Amount, _GridAmount, _TotalAmt;
            _Amount = 0; _TotalAmt = 0;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                {
                    _Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    GrdAccount.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    GrdAccount.Rows[i].Cells[3].Value = _GridAmount;
                    _TotalAmt = _TotalAmt + _GridAmount;
                    TotalVal = _TotalAmt.ToString();
                }
                else if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO") && (GrdAccount.CurrentRow.ToString() == (GrdAccount.RowCount - 2).ToString()))
                {
                    GrdAccount.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
                }
            }
            AccountTotalCal();
        }

        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();
        }


        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                }
                else
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            Double _Amount, _GridAmount, _TotalAmt;
            _Amount = 0; _TotalAmt = 0;

            if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO"))
            {
                //if (Convert.ToDouble(TxtTDSAmt.Text) > 0)
                //{
                //    //GrdAccount.Rows.Add();
                //    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                //    GrdAccount.Rows[e.RowIndex].Cells[1].Value = txtTdsAccCode.Text;
                //    GrdAccount.Rows[e.RowIndex].Cells[2].Value = txtTdsAccName.Text;
                //    GrdAccount.Rows[e.RowIndex].Cells[4].Value = TxtTDSAmt.Text;
                //}
                //if (Convert.ToDouble(TxtNetTot.Text) > 0)
                //{
                //    GrdAccount.Rows.Add();
                //    GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "TO";
                //    GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = TxtPartyCode.Text;
                //    GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = TxtPartyName.Text;
                //    GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = TxtNetTot.Text;
                //}
            }
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                {
                    _Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    GrdAccount.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    GrdAccount.Rows[i].Cells[3].Value = _GridAmount;
                    _TotalAmt = _TotalAmt + _GridAmount;
                    TotalVal = _TotalAmt.ToString();


                }
                else if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO") && (GrdAccount.CurrentRow.ToString() == (GrdAccount.RowCount - 2).ToString()))
                {
                    GrdAccount.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
                }

            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtVoucherDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void TxtVoucherDate_Validated(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                CodeGennew();
                string strmaxdate = "";
                if (TxtVoucherDate.Text != "")
                {
                    //strmaxdate = SW.SWGetMaxDate("Tbl_ExpenseJournalHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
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
        }

        private void DTP1_Leave(object sender, EventArgs e)
        {
            ////string strmaxdate = "";
            ////strmaxdate = SW.SWGetMaxDate("Tbl_ExpenseJournalHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
            ////if (strmaxdate != "")
            ////{
            ////    if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
            ////    {
            ////        TxtVoucherDate.Text = "";
            ////        MessageBox.Show("Invalid Date");
            ////    }
            ////}
        }

        private void GrdBill_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbGRN.Text == "Without GRN")
                {
                    if (GrdBill.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                        FrmV.Show(this);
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

        private void TxtSubTotal_TextChanged(object sender, EventArgs e)
        {

        }

        private void ChkTdsWithoutservice_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtSTPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void ChkTDSRnd_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
            for (int i = 0; i <= GrdAccount.RowCount - 1; i++)
            {
                String AccountCode = "";
                Double Amount = 0.00, Amount1 = 0.00;
                AccountCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                Amount1 = Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
                if (AccountCode == "A00222" || AccountCode == "A00223" || AccountCode == "A00224")
                {
                    if (ChkTDSRnd.Checked == true)
                    {
                        GrdAccount.Rows[i].Cells[3].Value = Math.Round(Amount);
                        GrdAccount.Rows[i].Cells[4].Value = Math.Round(Amount1);
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[4].Value = TxtTDSAmt.Text;
                    }
                }
            }
        }

        private void ChkRoundTax_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
            for (int i = 0; i <= GrdAccount.RowCount - 1; i++)
            {
                String AccountCode = "";
                Double Amount = 0.00, Amount1 = 0.00;
                AccountCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                Amount1 = Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
                if (AccountCode == "A00217")
                {
                    if (ChkRoundTax.Checked == true)
                    {
                        GrdAccount.Rows[i].Cells[3].Value = Math.Round(Amount);
                        GrdAccount.Rows[i].Cells[4].Value = Math.Round(Amount1);
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[3].Value = TxtTotTax.Text;
                    }
                }
            }
        }

        private void ChkRndED_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void FrmExpenseJournal_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Purchase Bill Entry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Purchase Bill Entry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void ChkFormReceived_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkFormReceived.Checked == true)
                {
                    LblFormRecvDate.Visible = true;
                    TxtFormRecvDt.Visible = true;
                    DTP5.Visible = true;
                    DTP5.BringToFront();
                    TxtFormRecvDt.Tag = "D Form Received Date";
                }
                else
                {
                    LblFormRecvDate.Visible = false;
                    TxtFormRecvDt.Visible = false;
                    DTP5.Visible = false;
                    TxtFormRecvDt.Tag = "";
                }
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFormRecvDt.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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

        private void TxtPackingForwardingPercent_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtPackingForwardingPercent.Text), e);
                if (TxtPackingForwardingPercent.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtPackingForwardingPercent.Text)))
                    {
                        TxtPackingForwardingPercent.Text = "";
                        TxtPackingForwardingPercent.Text = "";
                        TxtPackingForwardingPercent.Focus();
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

        private void TxtPackingForwardingPercent_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPackingForwardingPercent.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtPackingForwardingPercent.Text)))
                    {
                        TxtPackingForwardingPercent.Text = "";
                        TxtPackingForwardingPercent.Text = "";
                        TxtPackingForwardingPercent.Focus();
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

        private void TxtPackingForwardingAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(TxtPackingForwardingAmt.Text, e);
                }
                else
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

        private void TxtPackingForwardingAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotalWOPer();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtFreight.Text), e);
                if (TxtFreight.Text != "")
                {
                    //if (SW.SWChkPercentage(Convert.ToDouble(TxtFreight.Text)))
                    //{
                    TxtFreight.Text = "";
                    TxtFreight.Text = "";
                    TxtFreight.Focus();
                    //}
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

        private void TxtFreight_Validated(object sender, EventArgs e)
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

        private void TxtTotTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(TxtTotTax.Text, e);
                }
                else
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

        private void TxtTotTax_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    TxtTotTax.ReadOnly = false;
                }
                else
                {
                    TxtTotTax.ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTDSAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    TxtTDSAmt.ReadOnly = false;
                }
                else
                {
                    TxtTDSAmt.ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTDSAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    SW.SWNumeric(TxtTDSAmt.Text, e);
                }
                else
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

        private void TxtTDSAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotalWOPer();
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

        private void TxtBillNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "")
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_ExpenseJournalHt", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                }
                else
                {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_ExpenseJournalHt", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_ExpenseJournalHt", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblCostHelp.Visible = true;
                }
                if (CurrentCell == 1)
                {
                    CurrentCell = 0;
                    SendKeys.Send("{TAB}");
                    SendKeys.Send("{TAB}");
                    SendKeys.Send("{TAB}");
                    SendKeys.Send("{TAB}");
                    SendKeys.Send("{TAB}");
                }
                //CodeGen();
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
                    LblCostHelp.Visible = false;
                    TxtVoucherDate.Focus();
                }

                //CodeGen();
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                            //CodeGen();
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
                        MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void CostCenter_Click(object sender, EventArgs e)
        {
            try
            {
                PnlCostCenter.Visible = true;
                PnlCostCenter.BringToFront();
                GrdCostCenter.Rows.Clear();
                txtTotalAmount.Text = TxtGrandTot.Text;
                if (StrAction == "Save")
                {
                    dt = BL.SelectExpenseJournal("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            //if ((Dt.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (Dt.Rows[i][0].ToString() == TxtGroupHeadName.Text))
                            //{
                            GrdCostCenter.Rows.Add();
                            GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["CostCenterCode"].ToString();
                            GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["CostCenterName"].ToString();
                            GrdCostCenter.Rows[i].Cells[2].Value = "0.00";

                        }
                    }
                }
                else
                {
                    DisplayCostCentre(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectCostCentre");
                }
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
            int intCount = DtData4.Rows.Count;
            intCount = GrdCostCenter.Rows.Count;

            double Amount = 0;


            for (int i = 0; i < intCount - 1; i++)
            {
                if (GrdCostCenter.Rows[i].Cells[4].Value != null)
                {
                    Amount = Amount + Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value);
                }
            }

            if (Convert.ToDouble(txtTotalAmount.Text) == Amount)
            {
                intCount = DtData4.Rows.Count;
                if (intCount > 0)
                {
                    while (intCount > 0)
                    {
                        if (DtData4.Rows[intCount - 1][1].ToString() == lblAccCode.Text && DtData4.Rows[intCount - 1]["Flag"].ToString() == MainFlag)//GrdAccount.CurrentRow.Cells[1].Value.ToString())
                        {
                            DtData4.Rows.Remove(DtData4.Rows[intCount - 1]);
                        }

                        intCount -= 1;
                    }
                }
                intCount = GrdCostCenter.Rows.Count;
                DataRow drRow;
                for (int i = 0; i < intCount - 1; i++)
                {
                    if (GrdCostCenter.Rows[i].Cells[0].Value.ToString() != "")
                    {
                        drRow = DtData4.NewRow();
                        drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                        drRow["AccCode"] = lblAccCode.Text; //GrdAccount.CurrentRow.Cells[1].Value.ToString();
                        drRow["LocationCode"] = GrdCostCenter.Rows[i].Cells[0].Value.ToString();
                        drRow["CostCentreCode"] = GrdCostCenter.Rows[i].Cells[2].Value.ToString();
                        drRow["CostCentreName"] = GrdCostCenter.Rows[i].Cells[3].Value.ToString();
                        drRow["Amount"] = GrdCostCenter.Rows[i].Cells[4].Value.ToString();
                        drRow["Flag"] = MainFlag;
                        drRow["RowNo"] = GrdAccount.CurrentRow.Index.ToString();
                        drRow["SlNo"] = i + 1;

                        DtData4.Rows.Add(drRow);

                    }
                }
                CurrentCell = 1;
                PnlCostCenter.Visible = false;

            }
            else
            {
                MessageBox.Show("Cost Center Amount Mismatch");
                return;
            }





        }

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            PnlCostCenter.Visible = false;
        }

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdAccount.CurrentCell.ColumnIndex == 1)
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                FrmV.Show(this);
            }
            else
            {
                // e.SuppressKeyPress = false;
            }
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void cmbSeriveType_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (cmbSeriveType.Text == " ")
            {
                txtTaxableValuePer.Text = "0.00";
                txtProviderPer.Text = "0.00";
                txtRecipientPer.Text = "0.00";
                txtTaxableValue.Text = "0.00";
                txtProviderValue.Text = "0.00";
                txtRecipientValue.Text = "0.00";
            }
            else
            {
                dt = BL.SelectExpenseJournal(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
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

        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ExciseTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtExciseTaxName.Clear();
                    txtExcisetaxCode.Clear();
                    txtEdPer.Text = "0.00";
                    TxtCessPer.Text = "0.00";
                    TxtShCessPer.Text = "0.00";
                    txtEdAmount.Text = "0.00";
                    TxtCessAmt.Text = "0.00";
                    TxtShCessAmt.Text = "0.00";
                }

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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtSaleTaxName.Clear();
                    txtSaleTaxCode.Clear();
                    TxtSTPer.Text = "0.00";

                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscountPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTdsTypeCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTdsTypeCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {

                Callsearch("TDSType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtSubTotal_Validated(object sender, EventArgs e)
        {
            Digit();
            if (TxtSubTotal.Text != "")
            {
                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text)).ToString();
            }

            CalculateNetTotal();
        }

        private void txtServicetaxDescription_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ServiceTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtServicetaxDescription.Clear();
                    txtServicetaxCode.Clear();
                    txtSerTaxPer.Text = "0.00";
                    txtSerCessPer.Text = "0.00";
                    txtSerShCessPer.Text = "0.00";
                    txtSerTaxAmount.Text = "0.00";
                    txtSerCessAmount.Text = "0.00";
                    txtSerShCessAmount.Text = "0.00";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtServicetaxDescription_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtExciseTaxName_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtSaleTaxName_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtServiceValue_Validated(object sender, EventArgs e)
        {
            Digit();
            if (txtServiceValue.Text != "")
            {
                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(txtOtherValue.Text)).ToString();
            }
            CalculateNetTotal();
        }

        private void txtServiceValue_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtTDSPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTds30kvalue_Validated(object sender, EventArgs e)
        {
            // TDSValueCalculated();
            CalculateNetTotal();
        }

        private void txtTds30kvalue_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTdsAdvance_Validated(object sender, EventArgs e)
        {
            //TDSValueCalculated();
            CalculateNetTotal();
        }

        private void txttransporter_Validated(object sender, EventArgs e)
        {
            // TDSValueCalculated();
            CalculateNetTotal();
        }

        private void txtMaterial_Validated(object sender, EventArgs e)
        {
            //TDSValueCalculated();
            CalculateNetTotal();
        }

        private void txtOthers_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtOthers_Validated(object sender, EventArgs e)
        {
            //TDSValueCalculated();
            CalculateNetTotal();
        }

        private void txtTdsAdvance_TextChanged(object sender, EventArgs e)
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

        private void GrdAccount_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                MainFlag = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdAccount.Columns[e.ColumnIndex].Selected = false;
                            GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                            {
                                GrdAccount.Rows[0].Cells[3].Value = Convert.ToDouble(TxtGrandTot.Text);
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                if (e.RowIndex == 1)
                                {
                                    int intRowNo = e.RowIndex;

                                    if (ChkEdEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtEdPer.Text) > 0 && Convert.ToDouble(txtEdAmount.Text) > 0)
                                        {
                                            if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                            }
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgeCodeExcise.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgeNameExcise.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = txtEdAmount.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            intRowNo = intRowNo + 1;
                                            GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgeCodeCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgeNameCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = TxtCessAmt.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            intRowNo = intRowNo + 1;
                                            GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgeCodeShCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgeNameShCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = TxtShCessAmt.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                        }
                                    }
                                    if (ChkServiceEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtSerTaxPer.Text) > 0 && Convert.ToDouble(txtSerTaxAmount.Text) > 0)
                                        {
                                            if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                            }
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgerCodeSertax.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgerNameSertax.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = txtSerTaxAmount.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            intRowNo = intRowNo + 1;
                                            GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgerCodeSerCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgerNameSerCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = txtSerCessAmount.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            intRowNo = intRowNo + 1;
                                            GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgerCodeSerShCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgerNameSerShCess.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = txtSerShCessAmount.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                        }
                                    }
                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                        {
                                            if (Convert.ToDouble(txtEdPer.Text) > 0 && Convert.ToDouble(txtEdAmount.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgeCodeSaleTax.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgeNameSaleTax.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtSTAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            }
                                            else
                                            {
                                                //GrdAccount.Rows.Add();
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtLedgeCodeSaleTax.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtLedgeNameSaleTax.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtSTAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            }

                                        }
                                    }
                                    if (Convert.ToDouble(TxtFreight.Text) > 0)
                                    {
                                        if (intRowNo != e.RowIndex)
                                        {
                                            GrdAccount.Rows.Add();
                                            intRowNo = intRowNo + 1;
                                        }
                                        else
                                        {
                                            //GrdAccount.Rows.Add();

                                        }

                                        GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                        GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                        GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                        GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                        GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                    }
                                }
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                int MainToFlg = 0;
                                for (int g = 0; g < GrdAccount.Rows.Count; g++)
                                {
                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[g].Cells[1].Value)))
                                    {
                                        if (Convert.ToString(GrdAccount.Rows[g].Cells[1].Value) == TxtPartyCode.Text)
                                        {
                                            MainToFlg = 1;
                                        }
                                        if ((MainToFlg == 1) && (Convert.ToString(GrdAccount.Rows[g].Cells[1].Value) != txtTdsAccCode.Text))
                                        {
                                            MainToFlg = 2;
                                        }
                                    }
                                }
                                if (MainToFlg == 0)
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = TxtPartyCode.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = TxtPartyName.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = TxtNetTot.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";

                                    if (Convert.ToDouble(TxtTDSAmt.Text) > 0)
                                    {
                                        GrdAccount.Rows.Add();
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = TxtPartyCode.Text;
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = TxtPartyName.Text;
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = TxtTDSAmt.Text;
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                        GrdAccount.Rows.Add();
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "TO";
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = txtTdsAccCode.Text;
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = txtTdsAccName.Text;
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = TxtTDSAmt.Text;
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = "0.00";
                                    }

                                }
                                double dblgrandtotal = 0;

                                dblgrandtotal = Convert.ToDouble(TxtGrandTot.Text);// +Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text) - Convert.ToDouble(TxtDiscountAmt.Text);
                                if (ChkEdEligible.Checked == false)
                                {
                                    dblgrandtotal = dblgrandtotal + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                }
                                //if (ChkServiceEligible.Checked == false)
                                //{
                                //    dblgrandtotal = dblgrandtotal + Convert.ToDouble(txtSerTaxAmount.Text) + Convert.ToDouble(txtSerCessAmount.Text) + Convert.ToDouble(txtSerShCessAmount.Text);
                                //}
                                if (chkSaleTaxEligible.Checked == false)
                                {
                                    dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtSTAmt.Text);
                                }
                                GrdAccount.Rows[e.RowIndex].Cells[4].Value = dblgrandtotal.ToString();


                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            }
                        }
                    }
                    else if (e.ColumnIndex == 3 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        String CostCenterApplicable;
                        CostCenterApplicable = SW.SWGet_NameTwo("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                        if (CostCenterApplicable != "YES")
                        {
                            return;
                        }
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "")
                        {
                            DataTable dts = new DataTable();
                            dts = BL.SelectExpenseJournal(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "");
                            if (dts.Rows.Count > 0)
                            {
                                PnlCostCenter.Visible = true;
                                PnlCostCenter.BringToFront();
                                GrdCostCenter.Rows.Clear();
                                txtTotalAmount.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value);
                                lblAccCode.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value);
                                GrdCostCenter.Rows.Clear();
                                int intCount = DtData4.Rows.Count;
                                int intRow = 0;
                                if (DtData4.Rows.Count > 0)
                                {
                                    int fnFlg = 0;
                                    for (int i = 0; i <= intCount - 1; i++)
                                    {
                                        if (DtData4.Rows[i][1].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) && DtData4.Rows[i]["Flag"].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value))
                                        {
                                            GrdCostCenter.Rows.Add();
                                            GrdCostCenter.Rows[intRow].Cells[0].Value = DtData4.Rows[i]["LocationCode"].ToString();
                                            GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtData4.Rows[i]["LocationCode"].ToString());
                                            GrdCostCenter.Rows[intRow].Cells[2].Value = DtData4.Rows[i]["CostCentreCode"].ToString();
                                            GrdCostCenter.Rows[intRow].Cells[3].Value = DtData4.Rows[i]["CostCentreName"].ToString();
                                            GrdCostCenter.Rows[intRow].Cells[4].Value = DtData4.Rows[i]["Amount"].ToString();

                                            intRow++;
                                            fnFlg = 1;
                                        }
                                    }
                                    if (fnFlg == 0)
                                    {
                                        GrdCostCenter.Rows.Clear();
                                        dt = BL.SelectExpenseJournal(Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
                                        if (dt.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < dt.Rows.Count; i++)
                                            {
                                                //if ((Dt.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (Dt.Rows[i][0].ToString() == TxtGroupHeadName.Text))
                                                //{
                                                GrdCostCenter.Rows.Add();
                                                GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                                GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                                GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                                GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                                GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    //if (StrAction == "Save")
                                    //{
                                    dt = BL.SelectExpenseJournal(Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            //if ((Dt.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (Dt.Rows[i][0].ToString() == TxtGroupHeadName.Text))
                                            //{
                                            GrdCostCenter.Rows.Add();
                                            GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                            GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                            GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                            GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                                        }
                                    }
                                    //}
                                    //else
                                    //{
                                    //    DisplayCostCentre(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectCostCentre");
                                    //}
                                }
                            }
                        }
                    }
                    else if (e.ColumnIndex == 4 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "")
                        {
                            DataTable dts = new DataTable();
                            dts = BL.SelectExpenseJournal(Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "");
                            if (dts.Rows.Count > 0)
                            {
                                PnlCostCenter.Visible = true;
                                PnlCostCenter.BringToFront();
                                GrdCostCenter.Rows.Clear();
                                txtTotalAmount.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value);
                                lblAccCode.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value);
                                GrdCostCenter.Rows.Clear();
                                int intCount = DtData4.Rows.Count;
                                int intRow = 0;
                                if (DtData4.Rows.Count > 0)
                                {
                                    int fnFlg = 0;
                                    for (int i = 0; i <= intCount - 1; i++)
                                    {
                                        if (DtData4.Rows[i][1].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) && DtData4.Rows[i]["Flag"].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value))
                                        {
                                            GrdCostCenter.Rows.Add();
                                            GrdCostCenter.Rows[intRow].Cells[0].Value = DtData4.Rows[i]["LocationCode"].ToString();
                                            GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtData4.Rows[i]["LocationCode"].ToString());
                                            GrdCostCenter.Rows[intRow].Cells[2].Value = DtData4.Rows[i]["CostCentreCode"].ToString();
                                            GrdCostCenter.Rows[intRow].Cells[3].Value = DtData4.Rows[i]["CostCentreName"].ToString();
                                            GrdCostCenter.Rows[intRow].Cells[4].Value = DtData4.Rows[i]["Amount"].ToString();

                                            intRow++;
                                            fnFlg = 1;
                                        }
                                    }
                                    if (fnFlg == 0)
                                    {
                                        GrdCostCenter.Rows.Clear();
                                        dt = BL.SelectExpenseJournal(Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
                                        if (dt.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < dt.Rows.Count; i++)
                                            {
                                                //if ((Dt.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (Dt.Rows[i][0].ToString() == TxtGroupHeadName.Text))
                                                //{
                                                GrdCostCenter.Rows.Add();
                                                GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                                GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                                GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                                GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                                GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    //if (StrAction == "Save")
                                    //{
                                    dt = BL.SelectExpenseJournal(Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            //if ((Dt.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (Dt.Rows[i][0].ToString() == TxtGroupHeadName.Text))
                                            //{
                                            GrdCostCenter.Rows.Add();
                                            GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                            GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                            GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                            GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                                        }
                                    }
                                    //}
                                    //else
                                    //{
                                    //    DisplayCostCentre(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectCostCentre");
                                    //}
                                }
                            }
                        }
                    }

                }
                int count = 0;
                //int count1 = 0;
                count = GrdAccount.Rows.Count;
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtServiceTaxAmt_Validated(object sender, EventArgs e)
        {

        }

        private void txtSerTaxPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Paint(object sender, PaintEventArgs e)
        {
            Graphics gfx = e.Graphics;
            Pen p = new Pen(Color.Brown, 1);
            gfx.DrawLine(p, 0, 5, 0, e.ClipRectangle.Height - 2);
            gfx.DrawLine(p, 0, 5, 10, 5);
            gfx.DrawLine(p, 62, 5, e.ClipRectangle.Width - 2, 5);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, 5, e.ClipRectangle.Width - 2, e.ClipRectangle.Height - 2);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, e.ClipRectangle.Height - 2, 0, e.ClipRectangle.Height - 2);
        }

        private void groupBox2_Paint(object sender, PaintEventArgs e)
        {
            Graphics gfx = e.Graphics;
            Pen p = new Pen(Color.Brown, 1);
            gfx.DrawLine(p, 0, 5, 0, e.ClipRectangle.Height - 2);
            gfx.DrawLine(p, 0, 5, 10, 5);
            gfx.DrawLine(p, 62, 5, e.ClipRectangle.Width - 2, 5);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, 5, e.ClipRectangle.Width - 2, e.ClipRectangle.Height - 2);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, e.ClipRectangle.Height - 2, 0, e.ClipRectangle.Height - 2);
        }

        private void groupBox3_Paint(object sender, PaintEventArgs e)
        {
            Graphics gfx = e.Graphics;
            Pen p = new Pen(Color.Brown, 1);
            gfx.DrawLine(p, 0, 5, 0, e.ClipRectangle.Height - 2);
            gfx.DrawLine(p, 0, 5, 10, 5);
            gfx.DrawLine(p, 62, 5, e.ClipRectangle.Width - 2, 5);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, 5, e.ClipRectangle.Width - 2, e.ClipRectangle.Height - 2);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, e.ClipRectangle.Height - 2, 0, e.ClipRectangle.Height - 2);
        }

        private void groupBox4_Paint(object sender, PaintEventArgs e)
        {
            Graphics gfx = e.Graphics;
            Pen p = new Pen(Color.Brown, 1);
            gfx.DrawLine(p, 0, 5, 0, 152);
            gfx.DrawLine(p, 0, 5, 10, 5);
            gfx.DrawLine(p, 62, 5, e.ClipRectangle.Width - 2, 5);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, 5, e.ClipRectangle.Width - 2, 152);
            gfx.DrawLine(p, e.ClipRectangle.Width - 2, 152, 0, 152);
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

        private void ChkServiceValue_CheckedChanged(object sender, EventArgs e)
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

        private void TxtBillNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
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

        private void txtRecipientPer_KeyPress(object sender, KeyPressEventArgs e)
        {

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

        private void groupBox4_Enter(object sender, EventArgs e)
        {

        }

        private void GrdCostCenter_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdCostCenter.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotCostCenter.Text = (_TotalAmt.ToString());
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

        private void TxtBillDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void btnBillref_Click(object sender, EventArgs e)
        {
            GrpBills.Visible = true;
            GrpBills.BringToFront();
            //txtAmount.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text)).ToString();
            GrdBills.Rows.Clear();
            int intCount = dtDataBill.Rows.Count;
            int intRow = 0;
            if (dtDataBill.Rows.Count > 0)
            {
                for (int i = 0; i <= intCount - 1; i++)
                {

                    GrdBills.Rows.Add();
                    GrdBills.Rows[intRow].Cells[0].Value = dtDataBill.Rows[i]["AgainstRef"].ToString();
                    GrdBills.Rows[intRow].Cells[1].Value = dtDataBill.Rows[i]["BillNo"].ToString();
                    GrdBills.Rows[intRow].Cells[2].Value = Convert.ToDateTime(dtDataBill.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdBills.Rows[intRow].Cells[3].Value = dtDataBill.Rows[i]["BillAmount"].ToString();


                    intRow++;

                }
            }

        }

        private void BtnBillsCancel_Click(object sender, EventArgs e)
        {

            GrdBills.Rows.Clear();
            PnlCostCenter.Visible = false;
            GrpBills.Visible = false;
        }

        private void btnBillsOk_Click(object sender, EventArgs e)
        {
            int intCount = dtDataBill.Rows.Count;
            intCount = GrdBills.Rows.Count;

            // double Amount = 0;


            //for (int i = 0; i < intCount - 1; i++)
            //{
            //    if ((GrdBills.Rows[i].Cells[3].Value != null))
            //    {
            //        if (Convert.ToDouble(GrdBills.Rows[i].Cells[3].Value) > 0)
            //        {
            //            if ((GrdBills.Rows[i].Cells[1].Value != null))
            //            {
            //                string TDS = "";
            //                if (GrdBills.Rows[i].Cells[1].Value.ToString().Length > 2)
            //                {
            //                    TDS = GrdBills.Rows[i].Cells[1].Value.ToString().Substring(0, 3);
            //                }
            //                if (TDS != "TDS")
            //                {
            //                    Amount = Amount + Convert.ToDouble(GrdBills.Rows[i].Cells[3].Value);
            //                }
            //            }
            //        }
            //    }
            //}

            //if (Convert.ToDouble(txtAmount.Text) == Amount)
            //{

            dtDataBill.Rows.Clear();
            intCount = GrdBills.Rows.Count;

            for (int i = 0; i < intCount - 1; i++)
            {
                if ((GrdBills.Rows[i].Cells[1].Value != null))
                {
                    string TDS = "";
                    if (GrdBills.Rows[i].Cells[1].Value.ToString().Length > 2)
                    {
                        TDS = GrdBills.Rows[i].Cells[1].Value.ToString().Substring(0, 3);
                    }
                    if (TDS == "TDS")
                    {
                        GrdBills.Rows.RemoveAt(i);
                    }
                }
            }

            intCount = GrdBills.Rows.Count;

            DataRow drRow;
            for (int i = 0; i < intCount - 1; i++)
            {
                if (GrdBills.Rows[i].Cells[1].Value.ToString() != "")
                {
                    drRow = dtDataBill.NewRow();
                    drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                    drRow["AgainstRef"] = GrdBills.Rows[i].Cells[0].Value.ToString();
                    drRow["BillNo"] = GrdBills.Rows[i].Cells[1].Value.ToString();
                    drRow["BillDate"] = Convert.ToDateTime(GrdBills.Rows[i].Cells[2].Value).ToString("dd/MMM/yyyy");
                    drRow["BillAmount"] = GrdBills.Rows[i].Cells[3].Value.ToString();
                    drRow["SlNo"] = i + 1;

                    dtDataBill.Rows.Add(drRow);

                }
            }
            // GrdBills.Rows.Clear();
            PnlCostCenter.Visible = false;
            GrpBills.Visible = false;

            //}
            //else
            //{
            //    MessageBox.Show("Total Bill Amount Mismatch");
            //    return;
            //}
        }

        private void GrdCostCenter_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdBills_CellEnter(object sender, DataGridViewCellEventArgs e)
        {



            int intCount = dtDataBill.Rows.Count;
            intCount = GrdBills.Rows.Count;

            double Amount = 0;


            for (int i = 0; i < intCount - 1; i++)
            {
                if ((GrdBills.Rows[i].Cells[3].Value != null))
                {
                    if (Convert.ToDouble(GrdBills.Rows[i].Cells[3].Value) > 0)
                    {
                        if ((GrdBills.Rows[i].Cells[1].Value != null))
                        {
                            string TDS = "";
                            if (GrdBills.Rows[i].Cells[1].Value.ToString().Length > 2)
                            {
                                TDS = GrdBills.Rows[i].Cells[1].Value.ToString().Substring(0, 3);
                            }
                            if (TDS != "TDS")
                            {
                                Amount = Amount + Convert.ToDouble(GrdBills.Rows[i].Cells[3].Value);
                            }
                        }
                    }
                }
            }
            txtBillTotal.Text = Amount.ToString();
        }

        private void GrdBills_KeyDown(object sender, KeyEventArgs e)
        {


            if (GrdBills.CurrentCell.ColumnIndex == 2)
            {

                try
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyCode);
                    if ((int)e.KeyCode != (int)Keys.Enter & (int)e.KeyCode != (int)Keys.Back & (int)e.KeyCode != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, ((TextBoxBase)GrdBills.EditingControl));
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
                    MessageBox.Show(ex.Message.ToString());
                }
            }






            if (e.KeyCode == Keys.F2)
            {
                if (GrdBills.RowCount > 1)
                {
                    SW.STRowDelete(GrdBills);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdBills.Rows.Insert(GrdBills.CurrentRow.Index, DataGrid);
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTdsAccCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtTdsAccCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("TDSAccount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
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

        private void TxtVoucherDate_Leave(object sender, EventArgs e)
        {
            TxtPartyCode.Focus();
        }

        private void TxtPartyCode_Leave(object sender, EventArgs e)
        {
            //TxtSubTotal.Focus();
        }

        private void TxtSubTotal_Leave(object sender, EventArgs e)
        {
            //txtServiceValue.Focus();
        }

        private void txtServiceValue_Leave(object sender, EventArgs e)
        {
            GrdAccount.Focus();

        }

        private void txtOtherValue_Validated(object sender, EventArgs e)
        {
            Digit();
            if (txtOtherValue.Text != "")
            {
                TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(txtOtherValue.Text)).ToString();
            }
            CalculateNetTotal();
        }

        private void GrdBills_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void txtOtherValue_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtServiceValue_TextChanged_1(object sender, EventArgs e)
        {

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

        private void txtOtherValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtOtherValue.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotTax_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtAdditionalAmount_Validated(object sender, EventArgs e)
        {
            if (txtAdditionalAmount.Text != "")
            {

                CalculateNetTotal();
            }
        }

        private void GrdBills_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 1)
            {
                if (GrdBills.Rows[e.RowIndex].Cells[0].Value.ToString() == "New Ref.")
                {
                    DataTable dt1 = new DataTable();
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBills.Rows[e.RowIndex].Cells[1].Value)))
                    {
                        if (GrdBills.Rows[e.RowIndex].Cells[1].Value.ToString() != null)
                        {
                            dt1 = BL.SelectExpenseJournal(GrdBills.Rows[e.RowIndex].Cells[1].Value.ToString(), "BillExist", MdlAuto.StrAccYear, "", "", TxtPartyCode.Text);
                        }
                    }
                    if (dt1.Rows.Count > 0)
                    {
                        if (Convert.ToDouble(dt1.Rows[0][0].ToString()) > 0)
                        {
                            GrdBills.Rows[e.RowIndex].Cells[1].Value = "";
                            MessageBox.Show("Already Exist");

                        }
                        //GrdBills.Rows[e.RowIndex].Cells[1].Value = "";
                        //MessageBox.Show("Already Exist");
                    }
                }
            }
            if (e.ColumnIndex == 2)
            {

                try
                {
                    // LblSDate.Visible = false;
                    if (GrdBills.Rows[e.RowIndex].Cells[2].Value != null)
                    {
                        string BillDt = Convert.ToString(GrdBills.Rows[e.RowIndex].Cells[2].Value);
                        if (!string.IsNullOrEmpty(BillDt))
                        {
                            if (BillDt.Length < 10)
                            {
                                SW.IsDate(BillDt);
                                GrdBills.Rows[e.RowIndex].Cells[2].Value = "";
                                //TxtFrom.Focus();
                            }
                            else
                            {
                               //// TxtVoucherDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                                if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtVoucherDate.Text), Convert.ToDateTime(BillDt), "Voucher Date") == false)
                                {
                                    GrdBills.Rows[e.RowIndex].Cells[2].Value = "";
                                    //TxtFrom.Focus();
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














                //String VocherDt = TxtVoucherDate.Text;
                //string BillDt = Convert.ToString(GrdBills.Rows[e.RowIndex].Cells[2].Value);
                //if (!string.IsNullOrEmpty(VocherDt))
                //{
                //    if (!string.IsNullOrEmpty(BillDt))
                //    {
                //        if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(BillDt), Convert.ToDateTime(VocherDt), "VoucherDate") == false)
                //        {
                //        }
                //    }
                //}

            }



        }

        private void GrdAccount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                }
                else
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
            }
            if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) == "" || Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) == null)
            {
                GrdAccount.CurrentRow.Cells[1].ReadOnly = true;
                GrdAccount.CurrentRow.Cells[2].ReadOnly = true;
                //GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
            }
            else if(!string.IsNullOrEmpty(Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)))
            {
                GrdAccount.CurrentRow.Cells[1].ReadOnly = false;
                GrdAccount.CurrentRow.Cells[2].ReadOnly = false;
                //GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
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

        private void txtOtherValue_Enter(object sender, EventArgs e)
        {
            txtOtherValue.SelectAll();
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

        private void txtAdditionalAmount_Enter(object sender, EventArgs e)
        {
            txtAdditionalAmount.SelectAll();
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

        private void txtProvisions_Enter(object sender, EventArgs e)
        {
            txtProvisions.SelectAll();
        }

        private void BtnSProcess_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Process");
            Emp1();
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
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
            }
            if (TxtSPartyName.Text == "Press F1 For Help")
            {
                TxtSPartyName.Text = "";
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

            if (TxtSBillNo.Text == "")
            {
                TxtSBillNo.ForeColor = Color.Gray;
                TxtSBillNo.Text = "Press F1 For Help";
                this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
                this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
            }
            if (TxtSPartyName.Text == "")
            {
                TxtSPartyName.ForeColor = Color.Gray;
                TxtSPartyName.Text = "Press F1 For Help";
                this.TxtSPartyName.Leave += new System.EventHandler(this.TxtSPartyName_Leave);
                this.TxtSPartyName.Enter += new System.EventHandler(this.TxtSPartyName_Enter);
            }


        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        txtSLocationCode.Clear();
                        txtSLocationName.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtSLocationCode.Clear();
                    txtSLocationName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SPartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_Enter(object sender, EventArgs e)
        {
            if (TxtSPartyName.Text == "Press F1 For Help")
            {
                TxtSPartyName.Text = "";
                TxtSPartyName.ForeColor = Color.Black;
            }
        }

        private void TxtSPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtSPartyCode.Clear();
                        TxtSPartyName.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSPartyCode.Clear();
                    TxtSPartyName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_Leave(object sender, EventArgs e)
        {
            if (TxtSPartyName.Text.Length == 0)
            {
                TxtSPartyName.Text = "Press F1 For Help";
                TxtSPartyName.ForeColor = Color.LightGray;
            }
        }

        private void TxtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SBillNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
            FrmV.Show(this);
        }

        private void TxtSBillNo_Enter(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
                TxtSBillNo.ForeColor = Color.Black;
            }
        }

        private void TxtSBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtSBillNo.Clear();
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSBillNo.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                EnterLeave();
                FillGrid("");

                txtSLocationName.Clear();
                TxtSPartyCode.Clear();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void EnterLeave()
        {
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Help";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            TxtSVocherNo.ForeColor = Color.Gray;
            TxtSVocherNo.Text = "Press F1 For Help";
            this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
            this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

            TxtSPartyName.ForeColor = Color.Gray;
            TxtSPartyName.Text = "Press F1 For Help";
            this.TxtSPartyName.Leave += new System.EventHandler(this.TxtSPartyName_Leave);
            this.TxtSPartyName.Enter += new System.EventHandler(this.TxtSPartyName_Enter);

            TxtSBillNo.ForeColor = Color.Gray;
            TxtSBillNo.Text = "Press F1 For Help";
            this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
            this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
        }

        private void txtAdditionalAmount_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtProviderValue_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtSerTaxAmount_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtServiceTaxApplicable_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void GrdBills_KeyPress(object sender, KeyPressEventArgs e)
        {




        }

        private void GrdBills_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
            
        }

        private void GrdBills_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, (textBox1));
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBills_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
           

        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Expense Journal GST");
            GrdGRN.Rows.Clear();
            GrdBill.Rows.Clear();
            GrdAccount.Rows.Clear();
            SW.SWCntrlsClear(this);
            DtData4.Clear();
            dtDataBill.Clear();
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            Digit();
            string Vouch = VoucherNo;
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_ExpenseJournalHt", "VoucherNo", VoucherNo);
            TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            TxtVoucherDate.Text = Convert.ToDateTime(SW.SWGet_Name("VoucherDate", "Tbl_ExpenseJournalHt", "VoucherNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable("SelectHd", VoucherNo);
            DisplayItemDetails("SelectBill", VoucherNo);
            DisplayAccountDetails("SelectAccount", VoucherNo);
            DisplayHeaderTable("SelectHd", VoucherNo);
            DisplayCostCentre(VoucherNo, "SelectCostCentre");
            DisplayService(VoucherNo, "SelectService");
            AccountTotalCal();
            GridCalculate1();
            SubTotal();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void TxtNarration_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
        }

        private void TxtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "ExpenseJournalLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GrdAccount.Rows[0].Cells[1].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[0].Cells[1].Value)))
                    {
                        string Acccode = Convert.ToString(GrdAccount.Rows[0].Cells[1].Value);
                        Dt = BL.SelectNarration("", "ExpenseJournalLastLedger", Acccode);
                        if (Dt.Rows.Count > 0)
                        {
                            TxtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                        }
                        else
                        {
                            TxtNarration.Text = "";
                        }
                    }
                    else
                    {
                        TxtNarration.Text = "";
                    }
                }
            }
        }

        private void TxtNarration_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlPurchaseBill, e);
            base.OnKeyDown(e);

        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void txtCodeGen_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdService_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdService_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            GridCalculate1();
            SubTotal();
        }

        private void GrdService_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdService.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Service");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                FrmV.Show(this);
            }

            if (GrdService.CurrentCell.ColumnIndex == 6)
            {
                Callsearch("GSTTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                FrmV.Show(this);
            }
        }

        private void GrdService_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            GridCalculate1();
            SubTotal();
        }

        private void GrdService_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

        }

        private void GrdService_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdService, 0, 13);
                }
                if ((int)e.KeyCode == (int)Keys.F1)
                {

                    if (GrdService.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Service");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                        FrmV.Show(this);
                    }


                    if (GrdService.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("GSTTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdService.RowCount > 1)
                    {
                        SW.STRowDelete(GrdService);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdService.Rows.Insert(GrdService.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdService);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridCalculate1()
        {
            Double _GridAmount, GrdEdAmt;
            Double _Qty, _Rate, _Amount, _TotAmt, TotAccessableAmt, TotSerAmt, AccessableRate, SerRate, AccessableAmt,
                TotSerTaxAmt, _RateDiff, Discount_Per, Discount_Amount, TotalQty = 0, GST, GST1;
            _TotAmt = 0; TotAccessableAmt = 0; TotSerAmt = 0; GrdEdAmt = 0; _RateDiff = 0; Discount_Per = 0; Discount_Amount = 0;
            TotSerTaxAmt = 0; GST = 0; GST1 = 0;
            Double DisPer = 0, EdPer = 0, CessPer = 0, ShPer = 0, TaxPer = 0;
            String VatType = "";
            for (int i = 0; i < GrdService.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdService.Rows[i].Cells[2].Value);
                _Rate = Convert.ToDouble(GrdService.Rows[i].Cells[3].Value);
                _Amount = _Qty * _Rate;
                GrdService.Rows[i].Cells[4].Value = _Amount.ToString();

            }
        }

        private void GrdService_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                
                    if (GrdService.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("GSTTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExpenseJournalGST");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                 
               

            }
            e.Handled = true;
        }
    }


}


