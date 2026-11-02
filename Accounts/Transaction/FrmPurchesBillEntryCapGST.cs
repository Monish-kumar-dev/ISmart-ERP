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
    public partial class FrmPurchesBillEntryCapGST : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable DtBill = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtItems = new DataTable();
        DataTable Dt = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAccountDet = new DataTable();
        String LState = "", VState = "";
        String StrAction, StrErrorResult;
        Double PTotalDebit = 0;
        int _intIncNo;
        string allow = "";
        string TotalVal = "";
        string FlagG = "AJ";
        int GSTFLAG = 0; // 0 => INTRA STATE FOR(CGST,SGST) : 1 => For INTER STATE FOR(IGST) : 3 => Union Territory (UGST)
        String StateCode = "";// For GST

        public FrmPurchesBillEntryCapGST()
        {
            InitializeComponent();
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        //protected override void WndProc(ref Message m)
        //{
        //    if (m.Msg == WM_NCLBUTTONDBLCLK)
        //    {
        //        m.Result = IntPtr.Zero;
        //        return;
        //    }
        //    else if (m.Msg == WM_SYSCOMMAND)
        //    {
        //        int command = m.WParam.ToInt32() & 0xfff0;
        //        if (command == SC_MOVE)
        //            return;
        //    }
        //    base.WndProc(ref m);
        //}

        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                FlagG = "AJ";
                TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtVoucherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_PurchaseBillCapHd", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate.ToString() != "")
                        TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                }
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");

                if (MdlAuto.AccSerialNo == 0)
                {
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                else if (MdlAuto.AccSerialNo == 1)
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                //FlagG = "AJ";
                //txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM");
                //_intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                //TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                //TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                //TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }


            //if (TxtLocationCode.Text != "")
            //{
            //    FlagG = "AJ";
            //    txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM");
            //    _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
            //    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
            //    TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            //    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //}
        }
        private void CodeGennew()
        {
            if (TxtVoucherDate.Text != "")
            {
                if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                {

                    FlagG = "AJ";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    if (Convert.ToDateTime(TxtVoucherDate.Text) > Convert.ToDateTime(SW.SWDateNow().ToString("dd/MM/yyyy")))
                    {
                        MessageBox.Show("Voucher Date Should not be greater than Current date");
                        TxtVoucherDate.Text = "";
                    }
                }
                else
                {
                    TxtVoucherDate.Text = "";
                    MessageBox.Show("Voucher Date Should be Within the Accounting Year");
                }
            }
        }
        public void ChangeRecord(String StrAction)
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
                DeleteTable();
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(String FlagType)
        {

            if (StrAction == "Save")
            {
                FlagG = "AJ";
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                if (MdlAuto.AccSerialNo == 0)
                {
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                else if (MdlAuto.AccSerialNo == 1)
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PurchaseBillCapHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
             }
            
            String salHead = "", Narration;
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CheckSelect", typeof(string)));
            DtData.Columns.Add(new DataColumn("GrnNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RejectQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ChkInKgs", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdGRN.RowCount - 1; i++)
            {
                DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
                ch1 = (DataGridViewCheckBoxCell)GrdGRN.Rows[GrdGRN.Rows[i].Index].Cells[0];
                String Inkgs;
                if (Convert.ToString(GrdGRN.Rows[i].Cells[0].Value) == "True")
                {
                    Inkgs = "1";
                }
                else
                {
                    Inkgs = "0";
                }
                if (Inkgs == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["VoucherNo"] = Convert.ToString(com);
                    DRow["CheckSelect"] = "1";
                    DRow["GrnNo"] = Convert.ToString(GrdGRN.Rows[i].Cells[1].Value);
                    DRow["DcNo"] = Convert.ToString(GrdGRN.Rows[i].Cells[2].Value);
                    DRow["DcDate"] = Convert.ToString(GrdGRN.Rows[i].Cells[3].Value);
                    DRow["BillNo"] = Convert.ToString(GrdGRN.Rows[i].Cells[4].Value);
                    DRow["BillDate"] = Convert.ToString(GrdGRN.Rows[i].Cells[5].Value);
                    DRow["MaterialCode"] = Convert.ToString(GrdGRN.Rows[i].Cells[6].Value);
                    DRow["MaterialName"] = Convert.ToString(GrdGRN.Rows[i].Cells[7].Value);
                    DRow["ReceivedQty"] = Convert.ToString(GrdGRN.Rows[i].Cells[8].Value);
                    DRow["UOM"] = Convert.ToString(GrdGRN.Rows[i].Cells[9].Value);
                    DRow["Rate"] = Convert.ToString(GrdGRN.Rows[i].Cells[10].Value);
                    DRow["PoNo"] = Convert.ToString(GrdGRN.Rows[i].Cells[11].Value);
                    DRow["RejectQty"] = Convert.ToString(GrdGRN.Rows[i].Cells[12].Value);
                    DRow["ChkInKgs"] = Inkgs;
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DtData2.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("DifferentAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("DiscountPerchentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EdPerchentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EdAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CessPerchentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CessAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ShCessPerchentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ShCessAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("OtherCharges", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TaxType", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TaxPerchentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TaxAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceTaxPerchentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceTaxAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("InKgsQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Inputineligible", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceValue", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataRow DRow2 = null;
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["VoucherNo"] = Convert.ToString(com);
                DRow2["MaterialCode"] = Convert.ToString(GrdBill.Rows[i].Cells[0].Value);
                DRow2["MaterialName"] = Convert.ToString(GrdBill.Rows[i].Cells[1].Value);
                DRow2["ReceivedQty"] = Convert.ToString(GrdBill.Rows[i].Cells[2].Value);
                DRow2["Rate"] = Convert.ToString(GrdBill.Rows[i].Cells[3].Value);
                DRow2["Amount"] = Convert.ToString(GrdBill.Rows[i].Cells[4].Value);
                DRow2["DifferentAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[5].Value);
                DRow2["DiscountPerchentage"] = Convert.ToString(GrdBill.Rows[i].Cells[6].Value);
                DRow2["DiscountAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[7].Value);
                DRow2["EdAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[8].Value);
                DRow2["EdPerchentage"] = Convert.ToString(GrdBill.Rows[i].Cells[9].Value);
                DRow2["CessPerchentage"] = Convert.ToString(GrdBill.Rows[i].Cells[10].Value);
                DRow2["CessAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[11].Value);
                DRow2["ShCessPerchentage"] = Convert.ToString(GrdBill.Rows[i].Cells[12].Value);
                DRow2["ShCessAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[13].Value);
                DRow2["OtherCharges"] = Convert.ToString(GrdBill.Rows[i].Cells[14].Value);
                DRow2["TaxType"] = Convert.ToString(GrdBill.Rows[i].Cells[15].Value);
                DRow2["TaxPerchentage"] = Convert.ToString(GrdBill.Rows[i].Cells[16].Value);
                DRow2["TaxAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[17].Value);
                DRow2["ServiceTaxPerchentage"] = Convert.ToString(GrdBill.Rows[i].Cells[18].Value);
                DRow2["ServiceTaxAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[19].Value);
                DRow2["InKgsQty"] = Convert.ToString(GrdBill.Rows[i].Cells[20].Value);
                DRow2["Inputineligible"] = Convert.ToString(GrdBill.Rows[i].Cells[21].Value);
                DRow2["ServiceValue"] = Convert.ToString(GrdBill.Rows[i].Cells[22].Value);
                DRow2["SlNo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate1 = DtData2;
            }

            DtData3.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ByTo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("AccountCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("AccountName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Debit", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Credit", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));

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
                DRow3["SlNo"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate2 = DtData3;
            }


            DtAllocate3 = DtData4;
            String RndAmt, RndTax, RndEd, RndTdsTax, ServiceBased;
            if (ChkServiceValue.Checked == true)
            {
                ServiceBased = "1";
            }
            else
            {
                ServiceBased = "0";
            }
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
            if (ChkTdsWithoutservice.Checked == true)
            {
                RndTdsTax = "1";
            }
            else
            {
                RndTdsTax = "0";
            }

            int FormReceived = 0;

            if (ChkFormReceived.Checked == true)
            {
                FormReceived = 1;
            }
            else
            {
                FormReceived = 0;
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
            string forward = "";
            if (chkForward.Checked == true)
            {
                forward = "0";
            }
            else
            {
                forward = "1";
            }
            string SerTaxEligible = "0";
            if (ChkSerTaxEligible.Checked == true)
            {
                SerTaxEligible = "1";
            }
            int EdInputEligible = 0;
            if (chkEdEligible.Checked == true)
            {
                EdInputEligible = 1;
            }
            int SalesInputEligible = 0;
            if (chkSaleTaxEligible.Checked == true)
            {
                SalesInputEligible = 1;
            }

            #region GAC Transaction

            DataTable DeleteDtData = new DataTable();
            DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GAJ", "Delete");

            int j = 0;
            string CreditAccount = "0";
            string DebitAccount = "0";
            string DebitAccountName = "";
            string CreditAccountName = "";
            if (ChkCancel.Checked == false)
            {
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    if (GrdAccount.Rows[i].Cells[3].Value == null)
                    {
                        GrdAccount.Rows[i].Cells[3].Value = "0.00";
                    }
                    if (GrdAccount.Rows[i].Cells[4].Value == null)
                    {
                        GrdAccount.Rows[i].Cells[4].Value = "0.00";
                    }
                }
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
                    Narration = " Against Bill No " + TxtBillNo.Text;

                    if (ByTo == "BY")
                    {
                        dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GAJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }
                    if (ByTo == "TO")
                    {
                        dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GAJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }

                }
            }
            else
            {
                DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GAJ", "Delete");
            }
            #endregion

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                dt = BL.InsertPurchesBillCapital(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, CmbGRN.Text, CmbPurBillType.Text, CmbPartyType.Text, TxtPartyCode.Text, TxtPartyName.Text, TxtBillNo.Text, TxtBillDate.Text,
                TxtBillAmt.Text, txtBillDiffAmt.Text, TxtDiscountPer.Text, TxtDiscountAmt.Text, txtEdTaxPer.Text, TxtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, CmbSTType.Text,
                TxtSTPer.Text, TxtSTAmt.Text, RndEd, CmbBillType.Text, TxtTotTax.Text, RndTax, TxtTDSPer.Text, TxtTDSAmt.Text, TxtSCAmt.Text, TxtOcAmt.Text, TxtOtherCharge.Text, TxtGrandTot.Text, TxtNetTot.Text,
                TxtRndAmt.Text, RndAmt, TxtNarration.Text, TxtVoucherNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtSubTotal.Text,
                DtAllocate, DtAllocate1, DtAllocate2, FlagType, txtCodeGen.Text, FlagG, RndTdsTax, FormReceived, TxtFormRecvDt.Text, Cancel, TxtCancelReason.Text, TxtPackingForwardingPercent.Text, TxtPackingForwardingAmt.Text,
                TxtFreight.Text, TxtLocationCode.Text, DtAllocate3,
                txtTaxablePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtReceipientPer.Text, txtReceipientValue.Text, CboServiceType.Text, txtEDDesCode.Text, txtEdDesName.Text, txtEdAccCode.Text,
                txtEdAccName.Text, txtCessAccCode.Text, txtCessAccName.Text, txtShCessAccCode.Text, txtShCessAccName.Text, txtTaxDesCode.Text, txttaxDescriptionName.Text, txtTaxAccCode.Text, txtTaxAccName.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text,
                txtSerTaxDesCode.Text, txtSerTaxDesName.Text, txtServiceTaxPer.Text, txtServiceTaxValue.Text, txtSerCessPer.Text, txtSerCessValue.Text, txtSerShPer.Text, txtSerShValue.Text, cmbtds.Text, txtTdsValue.Text,
                txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtSerTaxPerAcc.Text, txtServiceTaxValue.Text, txtSerCessPerAcc.Text, txtSerCessAccName.Text, txtSerShCessPerAcc.Text, txtSerShCessAccName.Text, CboSerTaxApplicable.Text,
                TxtTDSAccCode.Text, TxtTDSAccName.Text, TxtTdsServiceTax.Text, ServiceBased, txtInputineligible.Text, forward, txtAdditionalAmount.Text, txtTotGoodsValue.Text, txtTotalSerValue.Text, SerTaxEligible
                 , EdInputEligible, SalesInputEligible,TxtInputInEligPer.Text);
            }
            
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                
                //if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                //    SW.PrintRpt("PurBill.rpt", "Tbl_PurchaseBillCapHd", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                //}


                string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                GrdGRN.Rows.Clear();
                GrdBill.Rows.Clear();
                GrdAccount.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData4.Rows.Clear();
                
                if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView Report2 = new FrmRptView("Reports//AssetJournal.rpt", ("({Tbl_PurchaseBillCapHd.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                    Report2.Show();
                }
                
                 //TxtVoucherNo.Focus();
                SW.SetFunctionalrights("Accounts","Asset Journal");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP1.Enabled = true;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                TxtLocationCode.Focus();
            }
            else
            {
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GAJ", "ROLLBACK");
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GPB";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVoucherNo.Text, Flg, "Delete");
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
                    SW.SWComSearch("Select distinct PartyCode,PartyName From Tbl_VendorHd", "SuppPo", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SubConPo":
                    SW.SWComSearch("Select distinct PartyCode,PartyName From Tbl_VendorHd ", "SubConPo", "PartyCode", "PartyName", this, "", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "PurchBill":
                    string str4 = "select distinct VoucherNo,VoucherDate from Tbl_PurchaseBillCapHd  where AccountYear='" + SW.AccountYear() + "' and VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                     if (txtSLocationCode.Text != "Press F1 For Help")
                    {
                        str4 = str4 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                    }
                     if (TxtSPartyCode.Text != "Press F1 For Help")
                    {
                        str4 = str4 + "and" + " " + "PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                    }

                    if (TxtSBillNo.Text != "Press F1 For Help")
                    {
                        str4 = str4 + "and" + " " + "BillNo=" + "'" + TxtSBillNo.Text + "'";
                    }
                   SW.SWComSearch(str4, "PurchBill", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Material":
                    SW.SWComSearch("SELECT * FROM(select ItemCode,ItemName,UOM From Tbl_ItemHd(NOLOCK) UNION ALL SELECT serviceCode,serviceName,'Service' FROM Tbl_Service(NOLOCK))A", "Material", "ItemCode", "ItemName", this, "", "Material/Service Code", "Material/Service Name", "Desc", "Uom", "Uom", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "Party":
                //    SW.SWComSearch("select distinct PartyCode,PartyName From Tbl_PurchaseBillCapHd", "Party", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "Account":
                    SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account where Accyear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location":
                    if ((Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "SWOT" || (Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "ADMIN")
                    {
                        SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location where Inactivate='0'", "Location", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                        break;


                case "CostCenter":
                    SW.SWComSearch("select distinct CostCenterCode,CostCenterName from Tbl_CostCenter", "CostCenter", "CostCenterCode", "CostCenterName", this, "", "CostCenter Code", "CostCenter Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ExciseTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0002' and Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SalesTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0001'and Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ServiceTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0003'", "ServiceTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "TDSType":
                    SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDSType", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SLocation":
                    string str = "select distinct a.LocationCode,b.LocationName from Tbl_PurchaseBillCapHd a , Tbl_Location b where a.LocationCode=b.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                     if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                     if (TxtSPartyCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                 
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                    SW.SWComSearch(str, "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;
                case "Party":

                    string str2 = "select distinct PartyCode,PartyName from Tbl_PurchaseBillCapHd  where AccountYear='" + SW.AccountYear() + "' and  VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";

                   if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                   if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                 
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        SW.SWComSearch(str2, "Party", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "SBillNo":
                    string str3 = "select distinct BillNo,BillDate from Tbl_PurchaseBillCapHd where AccountYear='" + SW.AccountYear() + "' and  VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";

                    if (txtSLocationCode.Text != "Press F1 For Help")
                    {
                        str3 = str3 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                    }
                    if (TxtSVocherNo.Text != "Press F1 For Help")
                    {
                        str3 = str3 + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                    }

                    if (TxtSPartyCode.Text != "Press F1 For Help")
                    {
                        str3 = str3 + "and" + " " + "PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                    }

                    SW.SWComSearch(str3, "SBillNo", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;
                case "GSTTax":
                    SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='GST'", "GSTTax", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SuppPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    CmbPurBillType.Text = SW.SWGet_Name("Manufacture", "Tbl_VendorHd", "PartyCode", FrmView.listvar);
                    DisplayDtSupplier(FrmView.listvar);
                      if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                     if (TxtPartyCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                    }
                    CmbPartyType.Focus();
                     DataTable dtservice = new DataTable();

                     dtservice = BL.SelectPurDetails(FrmView.listvar, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "","","","","");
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
                                    DtTds = BL.SelectPurDetails(TDSCategory, "TDSTypeCode", MdlAuto.StrAccYear, "", "", "","","","","");

                                    if (DtTds.Rows.Count > 0)
                                    {
                                        txtTdsTypeCode.Text = DtTds.Rows[0]["TDSTypeCode"].ToString();
                                        txtTdsTypeName.Text = DtTds.Rows[0]["TDSTypeName"].ToString();
                                        txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)).ToString();
                                      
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
                                                        TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                                        TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                                    }

                                                }
                                                else if (dt.Rows[0]["Company"].ToString() == "Firm")
                                                {
                                                    DataTable dt1 = new DataTable();
                                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "");
                                                    if (dt1.Rows.Count > 0)
                                                    {

                                                        TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                                        TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                                        TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                                    }

                                                }
                                                else if (dt.Rows[0]["Company"].ToString() == "Individual")
                                                {
                                                    DataTable dt1 = new DataTable();
                                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "");
                                                    if (dt1.Rows.Count > 0)
                                                    {
                                                        TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                                        TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                                        TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                                    }

                                                }
                                            }

                                        }
                                    }
                                }
                            }
                            ChkTDSRnd.Checked = true;

                    break;

                case "SLocation":
                    txtSLocationCode.Text = FrmView.listvar;
                    txtSlocationName.Text = FrmView.ListSubVar;
                    break;

                //case "Party":
                //    TxtSPartyCode.Text = FrmView.listvar;
                //    //TxtSPartyName.Text = FrmView.ListSubVar;
                //    break;

                case "SBillNo":
                    TxtSBillNo.Text = FrmView.listvar;

                    break;   

                case "SubConPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                                        LState=SW.SWGet_Name("StateName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                     StateCode = SW.SWGet_Name("StateCode", "TBl_Location", "LocationCode", TxtLocationCode.Text);

                     if (TxtPartyCode.Text != "")
                     {
                         VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                     }

 
                    // DisplayDtSubContractor(FrmView.listvar);
                    //  DisplayDtSupplier(FrmView.listvar);
                    break;

                case "Party":
                    TxtSPartyCode.Text = FrmView.listvar;
                    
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
                        GrdAccount.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                        GrdAccount.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                        GrdAccount.Rows[RowCount - 1].Cells[3].Selected = true;
                        GrdAccount.CurrentCell = GrdAccount.Rows[RowCount - 1].Cells[3];
                    }
                    else
                    {
                        GrdAccount.CurrentRow.Cells[1].Value = FrmView.listvar;
                        GrdAccount.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                        {
                            GrdAccount.CurrentRow.Cells[4].Selected = true;
                            GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[4];
                        }
                        else
                        {
                            GrdAccount.CurrentRow.Cells[3].Selected = true;
                            GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[3];
                        }
                    }
                    break;
                //case "PurchBill":
                //    string Vouch = FrmView.listvar;
                //    string[] Vouchno;
                //    Vouchno = Vouch.Split("/".ToCharArray());
                //    TxtVoucherNo.Text = Vouchno[0];
                //    TxtAccountYear.Text = Vouchno[1];
                //    TxtVoucherDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                //    string Type;
                //    string Type3;
                //    string Type2;
                //    Type = "SelectHd";
                //    DisplayHeaderTable(Type, FrmView.listvar);
                //    Type2 = "SelectGRN";
                //    DisplayGRNDetails(Type2, FrmView.listvar);
                //    Type3 = "SelectBill";
                //    DisplayItemDetails(Type3, FrmView.listvar);                        
                //     GridCalculate();
                //     CalculateNetTotal();
                //    break;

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
                            GrdBill.CurrentRow.Cells[2].Selected = true;
                            GrdBill.CurrentCell = GrdBill.CurrentRow.Cells[2];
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
                                         LState=SW.SWGet_Name("StateName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                     StateCode = SW.SWGet_Name("StateCode", "TBl_Location", "LocationCode", TxtLocationCode.Text);

                     if (TxtPartyCode.Text != "")
                     {
                         VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                     }

 
                    TxtLocName.Text = FrmView.ListSubVar;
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


                case "ServiceTax":
                    txtSerTaxDesCode.Text = FrmView.listvar;
                    txtSerTaxDesName.Text = FrmView.ListSubVar;
                    dt = BL.SelectPurDetailsCapital(txtSerTaxDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtServiceTaxPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtSerTaxPerAcc.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtSerTaxAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            txtSerCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtSerCessPerAcc.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtSerCessAccName.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            txtSerShPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtSerShCessPerAcc.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtSerShCessAccName.Text = dt.Rows[0]["SDescription3"].ToString();
                        }
                        for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                        {
                            GrdBill.Rows[i].Cells[8].Value = txtServiceTaxPer.Text;
                            GrdBill.Rows[i].Cells[10].Value = txtSerCessPer.Text;
                            GrdBill.Rows[i].Cells[12].Value = txtSerShPer.Text;
                        }
                        GridCalculate();
                        //SubTotal();

                        CalculateNetTotal();
                    }
                    break;
                case "GSTTax":
                    RowCount = GrdBill.RowCount;
                    if ((GrdBill.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        GrdBill.Rows[RowCount - 1].Cells[25].Value = FrmView.listvar;
                        GrdBill.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar1;
                        GrdBill.Rows[RowCount - 1].Cells[23].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCount - 1].Cells[24].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                    }
                    else
                    {
                        GrdBill.CurrentRow.Cells[25].Value = FrmView.listvar;
                        GrdBill.CurrentRow.Cells[9].Value = FrmView.ListSubVar1;
                        GrdBill.CurrentRow.Cells[23].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells[24].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                    }
                    break;


                case "ExciseTax":
                    txtEDDesCode.Text = FrmView.listvar;
                    txtEdDesName.Text = FrmView.ListSubVar;
                    dt = BL.SelectPurDetailsCapital(txtEDDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtEdTaxPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtEdAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtEdAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtCessAccCode.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtCessAccName.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtShCessAccCode.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtShCessAccName.Text = dt.Rows[0]["SDescription3"].ToString();
                        }

                        for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                        {
                            GrdBill.Rows[i].Cells[9].Value = txtEdTaxPer.Text;
                            GrdBill.Rows[i].Cells[10].Value = TxtCessPer.Text;
                            GrdBill.Rows[i].Cells[12].Value = TxtShCessPer.Text;
                        }
                        GridCalculate();
                        //SubTotal();
                        CalculateNetTotal();
                    }

                    break;
                case "SalesTax":
                    txtTaxDesCode.Text = FrmView.listvar;
                    txttaxDescriptionName.Text = FrmView.ListSubVar;
                    dt = BL.SelectPurDetailsCapital(txtTaxDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtTaxAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtTaxAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                        {
                            GrdBill.Rows[i].Cells[15].Value = CmbSTType.Text;
                            GrdBill.Rows[i].Cells[16].Value = TxtSTPer.Text;

                        }
                        GridCalculate();
                        //SubTotal();
                        CalculateNetTotal();
                    }
                    break;

                case "TDSType":
                    txtTdsTypeCode.Text = FrmView.listvar;
                    txtTdsTypeName.Text = FrmView.ListSubVar;
                   /* txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)).ToString();
                    if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                    {
                        txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                    }
                    if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                    {
                        txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                    }
                    if (Convert.ToDouble(txttransporter.Text) > 0)
                    {
                        txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txttransporter.Text)).ToString();
                    }
                    if (Convert.ToDouble(txtMaterial.Text) > 0)
                    {
                        txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtMaterial.Text)).ToString();
                    }
                    if (Convert.ToDouble(txtOthers.Text) > 0)
                    {
                        txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtOthers.Text)).ToString();
                    }
                    */

                    //txtTdsValue.Text = (Convert.ToDouble(txtTotGoodsValue.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(TxtTdsServiceTax.Text)).ToString();
                    txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(TxtTdsServiceTax.Text)).ToString();
                    dt = BL.SelectPurDetailsCapital(TxtPartyCode.Text, "Company", MdlAuto.StrAccYear, "", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["Company"].ToString() != "")
                        {
                            if (dt.Rows[0]["Company"].ToString() == "Company")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectPurDetailsCapital(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "","","");
                                if (dt1.Rows.Count > 0)
                                {
                                    TxtTDSPer.Text = dt1.Rows[0]["Company"].ToString();
                                    TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                    TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                }

                            }
                            else if (dt.Rows[0]["Company"].ToString() == "Firm")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectPurDetailsCapital(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "","","");
                                if (dt1.Rows.Count > 0)
                                {

                                    TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                    TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                    TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                }
                            }
                            else if (dt.Rows[0]["Company"].ToString() == "Individual")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectPurDetailsCapital(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "","","");
                                if (dt1.Rows.Count > 0)
                                {
                                    TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                    TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                    TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                }
                            }
                        }
                    }
                    //TxtTDSPer.Text = "2";
                    ChkTDSRnd.Checked = true;
                    CalculateNetTotal();
                    break;
            }
        }

        public void DisplayHeaderTable(String Type, String VoucheNo)
        {
           // String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
            DtBill = BL.SelectPurDetailsCapital(VoucheNo, "SelectHd", "", "", "", "","","");
            if (DtBill.Rows.Count > 0)
            {
                txtCodeGen.Text = DtBill.Rows[0]["Codegen"].ToString();
                TxtAccountYear.Text = DtBill.Rows[0]["AccountYear"].ToString();
                CmbGRN.Text = DtBill.Rows[0]["GrnType"].ToString();
                CmbPurBillType.Text = DtBill.Rows[0]["PurchaseBillType"].ToString();
                CmbPartyType.Text = DtBill.Rows[0]["PartyType"].ToString();
                TxtPartyCode.Text = DtBill.Rows[0]["PartyCode"].ToString();
                TxtPartyName.Text = DtBill.Rows[0]["PartyName"].ToString();
                TxtBillNo.Text = DtBill.Rows[0]["BillNo"].ToString();
                if (Convert.ToString(DtBill.Rows[0]["BillDate"]) == "")
                {
                    TxtBillDate.Text = "";
                }
                else
                {
                    TxtBillDate.Text = Convert.ToDateTime(DtBill.Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                }
                if (DtBill.Rows[0]["ChkWithoutSer"].ToString() == "1")
                {
                    ChkTdsWithoutservice.Checked = true;
                }
                else
                {
                    ChkTdsWithoutservice.Checked = false;
                }
                TxtSubTotal.Text = DtBill.Rows[0]["SubTotal"].ToString();
                TxtBillAmt.Text = DtBill.Rows[0]["BillAmount"].ToString();
                txtBillDiffAmt.Text = DtBill.Rows[0]["BillDifferentAmount"].ToString();
                TxtDiscountPer.Text = DtBill.Rows[0]["DiscountPerchentage"].ToString();
                TxtDiscountAmt.Text = DtBill.Rows[0]["DiscountAmount"].ToString();
                TxtPackingForwardingPercent.Text = DtBill.Rows[0]["PackingForwardingPer"].ToString();
                TxtPackingForwardingAmt.Text = DtBill.Rows[0]["PackingForwardingAmount"].ToString();
                txtEdTaxPer.Text = DtBill.Rows[0]["EdPerchentage"].ToString();
                TxtEdAmount.Text = DtBill.Rows[0]["EdAmount"].ToString();
                TxtCessPer.Text = DtBill.Rows[0]["CessPerchentage"].ToString();
                TxtCessAmt.Text = DtBill.Rows[0]["CessAmount"].ToString();
                TxtShCessPer.Text = DtBill.Rows[0]["ShCessPerchentage"].ToString();
                TxtShCessAmt.Text = DtBill.Rows[0]["ShCessAmount"].ToString();
                CmbSTType.Text = DtBill.Rows[0]["StType"].ToString();
                TxtSTPer.Text = DtBill.Rows[0]["StPerchentage"].ToString();
                TxtSTAmt.Text = DtBill.Rows[0]["StAmount"].ToString();
                TxtFreight.Text = DtBill.Rows[0]["Freight"].ToString();
                if (DtBill.Rows[0]["CheckRoundEd"].ToString() == "1")
                {
                    ChkRndED.Checked = true;
                }
                else
                {
                    ChkRndED.Checked = false;
                }
                CmbBillType.Text = DtBill.Rows[0]["BillType"].ToString();
                TxtTotTax.Text = DtBill.Rows[0]["TaxTotal"].ToString();

                if (DtBill.Rows[0]["CheckRoundTax"].ToString() == "1")
                {
                    ChkRoundTax.Checked = true;
                }
                else
                {
                    ChkRoundTax.Checked = false;
                }

                TxtTDSPer.Text = DtBill.Rows[0]["TdsPerchentage"].ToString();
                TxtTDSAmt.Text = DtBill.Rows[0]["TdsAmount"].ToString();
                TxtSCAmt.Text = DtBill.Rows[0]["ScAmount"].ToString();
                TxtOcAmt.Text = DtBill.Rows[0]["OcAmount"].ToString();
                TxtOtherCharge.Text = DtBill.Rows[0]["OtherCharges"].ToString();
                TxtGrandTot.Text = DtBill.Rows[0]["GrandTotal"].ToString();
                TxtSubTotal.Text = DtBill.Rows[0]["GrandTotal"].ToString();
                TxtNetTot.Text = DtBill.Rows[0]["NetTotal"].ToString();
                TxtRndAmt.Text = DtBill.Rows[0]["RoundAmount"].ToString();
                if (DtBill.Rows[0]["CheckRoundAmount"].ToString() == "1")
                {
                    ChkRndAmt.Checked = true;
                }
                else
                {
                    ChkRndAmt.Checked = false;
                }
                TxtNarration.Text = DtBill.Rows[0]["Narration"].ToString();
                if (DtBill.Rows[0]["FormReceived"].ToString() == "1")
                {
                    ChkFormReceived.Checked = true;
                }
                else
                {
                    ChkFormReceived.Checked = false;
                }
                if (Convert.ToString(DtBill.Rows[0]["FormReceivedDate"]) == "")
                {
                    TxtFormRecvDt.Text = "";
                }
                else
                {
                    TxtFormRecvDt.Text = Convert.ToDateTime(DtBill.Rows[0]["FormReceivedDate"]).ToString("dd/MM/yyyy");
                }
                if (DtBill.Rows[0]["Cancel"].ToString() == "1")
                {
                    ChkCancel.Checked = true;
                }
                else
                {
                    ChkCancel.Checked = false;
                }
                TxtCancelReason.Text = DtBill.Rows[0]["CancelReason"].ToString();

                TxtLocationCode.Text = DtBill.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtTotGoodsValue.Text = DtBill.Rows[0]["TotalGoodsValue"].ToString();
                txtTotalSerValue.Text = DtBill.Rows[0]["TotalServiceValue"].ToString();


                txtTaxablePer.Text = DtBill.Rows[0]["TaxablePer"].ToString();
                txtTaxableValue.Text = DtBill.Rows[0]["TaxableValue"].ToString();
                txtProviderPer.Text = DtBill.Rows[0]["ProviderPer"].ToString();
                txtProviderValue.Text = DtBill.Rows[0]["ProviderValue"].ToString();
                txtReceipientPer.Text = DtBill.Rows[0]["ReceipientPer"].ToString();
                txtReceipientValue.Text = DtBill.Rows[0]["ReceipientValue"].ToString();
                txtEDDesCode.Text = DtBill.Rows[0]["EdDesCode"].ToString();
                txtEdDesName.Text = DtBill.Rows[0]["EdDesName"].ToString();
                CboServiceType.Text = DtBill.Rows[0]["ServiceType"].ToString();

                txtEdAccCode.Text = DtBill.Rows[0]["EdLedgerCode"].ToString();
                txtEdAccName.Text = DtBill.Rows[0]["EdLedgerName"].ToString();
                txtCessAccCode.Text = DtBill.Rows[0]["CessLedgerCode"].ToString();
                txtCessAccName.Text = DtBill.Rows[0]["CessLedgerName"].ToString();
                txtShCessAccCode.Text = DtBill.Rows[0]["ShLedgerCode"].ToString();
                txtShCessAccName.Text = DtBill.Rows[0]["ShLedgerName"].ToString();
                txtTaxDesCode.Text = DtBill.Rows[0]["TaxDesCode"].ToString();
                txttaxDescriptionName.Text = DtBill.Rows[0]["TaxDesName"].ToString();
                txtTaxAccCode.Text = DtBill.Rows[0]["TaxLedgerCode"].ToString();

                txtTaxAccName.Text = DtBill.Rows[0]["TaxLedgerName"].ToString();
                txtTdsTypeCode.Text = DtBill.Rows[0]["TdsLedgerCode"].ToString();
                txtTdsTypeName.Text = DtBill.Rows[0]["TdsLedgerName"].ToString();

                txtSerTaxDesName.Text = DtBill.Rows[0]["SerTaxDesName"].ToString();
                txtSerTaxDesCode.Text = DtBill.Rows[0]["SerTaxDescode"].ToString();
                txtServiceTaxPer.Text = DtBill.Rows[0]["ServiceTaxPer"].ToString();
                txtServiceTaxValue.Text = DtBill.Rows[0]["ServiceTaxValue"].ToString();
                txtSerCessPer.Text = DtBill.Rows[0]["SerCessPer"].ToString();
                txtSerCessValue.Text = DtBill.Rows[0]["SerCessVal"].ToString();
                txtSerShPer.Text = DtBill.Rows[0]["SerShPer"].ToString();
                txtSerShValue.Text = DtBill.Rows[0]["SerShValue"].ToString();
                cmbtds.Text = DtBill.Rows[0]["TdsType"].ToString();
                txtTdsValue.Text = DtBill.Rows[0]["TdsValue"].ToString();
                txtTds30kvalue.Text = DtBill.Rows[0]["Tds30kValue"].ToString();
                txtTdsAdvance.Text = DtBill.Rows[0]["TdsAdvanceValue"].ToString();
                txttransporter.Text = DtBill.Rows[0]["TransporterValue"].ToString();
                txtMaterial.Text = DtBill.Rows[0]["MaterialValue"].ToString();
                txtOthers.Text = DtBill.Rows[0]["OthersValue"].ToString();

                txtSerTaxPerAcc.Text = DtBill.Rows[0]["SerTaxPerLedger"].ToString();
                txtSerTaxAccName.Text = DtBill.Rows[0]["SerTaxValLedger"].ToString();
                txtSerCessPerAcc.Text = DtBill.Rows[0]["SerCessPerLedger"].ToString();
                txtSerCessAccName.Text = DtBill.Rows[0]["SerCessValLedger"].ToString();
                txtSerShCessAccName.Text = DtBill.Rows[0]["SerShCessPerLedger"].ToString();
                txtSerCessAccName.Text = DtBill.Rows[0]["SerShCessValLedger"].ToString();
                CboSerTaxApplicable.Text = DtBill.Rows[0]["ServiceApplicable"].ToString();

                TxtTDSAccCode.Text = DtBill.Rows[0]["TdsAccountCode"].ToString();
                TxtTDSAccName.Text = DtBill.Rows[0]["TdsAccountName"].ToString();
                TxtTdsServiceTax.Text = DtBill.Rows[0]["TdsServiceTax"].ToString();
                txtInputineligible.Text = DtBill.Rows[0]["Inputineligible"].ToString();
                txtAdditionalAmount.Text = DtBill.Rows[0]["AddtionalAmount"].ToString();
                if (DtBill.Rows[0]["ChkServiceValueBased"].ToString() == "1")
                {
                    ChkServiceValue.Checked = true;
                }
                else
                {
                    ChkServiceValue.Checked = false;
                }
                if (DtBill.Rows[0]["forward"].ToString() == "1")
                {
                    chkForward.Checked = true;
                }
                else
                {
                    chkForward.Checked = false;
                }
                if (DtBill.Rows[0]["SerTaxEligible"].ToString() == "1")
                {
                    ChkSerTaxEligible.Checked = true;
                }
                else
                {
                    ChkSerTaxEligible.Checked = false;
                }
                if (Convert.ToInt16(DtBill.Rows[0]["EdInputEligible"]) == 1)
                {
                    chkEdEligible.Checked = true;
                }
                else
                {
                    chkEdEligible.Checked = false;
                }
                if (Convert.ToInt16(DtBill.Rows[0]["SalesInputEligible"]) == 1)
                {
                    chkSaleTaxEligible.Checked = true;
                }
                else
                {
                    chkSaleTaxEligible.Checked = false;
                }
                TxtInputInEligPer.Text = DtBill.Rows[0]["InputInEligPer"].ToString();
            }
        }
        private void SubTotal()
        {

            Double TotWithPackFwd = 0,PackFwd = 0,_Amount, _GridAmount, _TotalAmt,TotDisAmt, dblServiceValue = 0, TotalDis = 0, GST = 0.00, GST1 = 0.00, _Tax = 0.00, _Net = 0.00, _TotTax = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00;
            _Amount = 0; _TotalAmt = 0;
            DtAccountDet.Rows.Clear();
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);
                GrdBill.Rows[i].Cells[4].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);
                GrdBill.Rows[i].Cells[4].Value = _GridAmount;
                PackFwd = Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
                TotWithPackFwd = TotWithPackFwd + PackFwd;
                TotDisAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value);
                TotalDis = TotalDis + Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value);
                dblServiceValue = dblServiceValue + Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value);
                if (Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) > 0.00)
                {
                    if (LState == VState)
                    {
                        GST = Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value);
                    }
                }
                else
                {
                    GST = 0.00;
                }
                GrdBill.Rows[i].Cells[10].Value = GST;
                GrdBill.Rows[i].Cells[12].Value = GST;
                GrdBill.Rows[i].Cells[16].Value = GST1;
                //GrdBill[i + 1, 13] = GST;
                //GrdBill[i + 1, 15] = GST;
                //GrdBill[i + 1, 17] = GST1;
                GrdBill.Rows[i].Cells[11].Value = Math.Round((((_Amount + PackFwd - TotDisAmt) * GST) / 100), 2);
                GrdBill.Rows[i].Cells[13].Value = Math.Round((((_Amount + PackFwd - TotDisAmt) * GST) / 100), 2);
                GrdBill.Rows[i].Cells[17].Value = Math.Round((((_Amount + PackFwd - TotDisAmt) * GST1) / 100), 2);
                //GrdBill[i + 1, 14] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 16] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 18] = (_TotalAmt * GST1) / 100;
                CGST = CGST + Math.Round(((_Amount + PackFwd - TotDisAmt) * GST) / 100,2);
                SGST = SGST + Math.Round(((_Amount + PackFwd - TotDisAmt) * GST) / 100,2);
                IGST = IGST + Math.Round(((_Amount + PackFwd - TotDisAmt) * GST1) / 100, 2);
                UTGST = 0.00;
                //_Tax = Convert.ToDouble(GrdBill.Rows[i].Cells[14].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[20].Value);
                //_Net = Math.Round(_Amount, 2) + _Tax;
                //GrdBill.Rows[i].Cells[21].Value = Math.Round(_Net, 2);
                //_GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value);
                //_TotAmt = _TotAmt + _GridAmount;
                //GrdBill[i + 1, 21] = Math.Round(_Net, 2);
                _TotTax = _TotTax + _Tax;

                
                string strAccCode = "";
                string strAccName = "";
                string MainCode = "";
                String GSTName = "";
                double amount = 0;
                DataRow DRow8;

                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells[0].Value)))
                    {

                        MainCode = Convert.ToString(GrdBill.Rows[i].Cells[25].Value);
                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);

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
                                        amount = Math.Round(Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value), 2);
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "CGST";
                                        amount = Math.Round(Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value), 2);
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
                                amount = Math.Round(Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value), 2);
                            }

                            DRow8 = DtAccountDet.NewRow();
                            DRow8["ProductCode"] = Convert.ToString(strAccCode);
                            DRow8["MainGroup"] = Convert.ToString(GSTName);
                            DRow8["AccCode"] = Convert.ToString(strAccCode);
                            DRow8["AccName"] = Convert.ToString(strAccName);
                            DRow8["Value"] = Math.Round(Convert.ToDouble(amount), 0, MidpointRounding.AwayFromZero);
                            DtAccountDet.Rows.Add(DRow8);
                        }
                    }
                }
            }

            TxtTotTax.Text = Convert.ToString(Math.Round(CGST, 0, MidpointRounding.AwayFromZero) + Math.Round(SGST, 0, MidpointRounding.AwayFromZero) + Math.Round(IGST, 0, MidpointRounding.AwayFromZero) + Math.Round(UTGST, 0, MidpointRounding.AwayFromZero));
            GrdTaxDetails.Rows.Count = 1;
            if (CGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = Math.Round(CGST, 0, MidpointRounding.AwayFromZero).ToString();
            }
            if (SGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = Math.Round(SGST, 0, MidpointRounding.AwayFromZero).ToString();
            }
            if (IGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = Math.Round(IGST, 0, MidpointRounding.AwayFromZero).ToString();
            }
            if (UTGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UTGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = Math.Round(UTGST, 0, MidpointRounding.AwayFromZero).ToString();
            }
            SW.SWRowHeaderNocomp(GrdTaxDetails);
            TxtPackingForwardingAmt.Text = TotWithPackFwd.ToString();
            TxtGrandTot.Text = ((_TotalAmt + Convert.ToDouble(TxtTotTax.Text)).ToString());
            TxtSubTotal.Text = ((_TotalAmt +TotWithPackFwd).ToString());
            txtTotGoodsValue.Text = ((_TotalAmt + TotWithPackFwd).ToString());
            txtTotalSerValue.Text = dblServiceValue.ToString();
            txtTotalDiscount.Text = TotalDis.ToString();

        }
        public void DisplayGRNDetails(String Type2, String VoucheNo)
        {
            DataTable DtGrn = new DataTable();
            DtGrn = BL.SelectPurDetailsCapital(VoucheNo, "SelectGRN", "", "", "", "","","");
            if (DtGrn.Rows.Count > 0)
            {
                GrdGRN.Rows.Clear();
                for (int i = 0; i < DtGrn.Rows.Count; i++)
                {
                    GrdGRN.Rows.Add();
                    if (DtGrn.Rows[i]["CheckSelect"].ToString() == "1")
                    {
                        GrdGRN.Rows[i].Cells[0].Value = true;
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells[0].Value = false;
                    }
                    GrdGRN.Rows[i].Cells[1].Value = DtGrn.Rows[i]["GrnNo"].ToString();
                    GrdGRN.Rows[i].Cells[2].Value = DtGrn.Rows[i]["DcNo"].ToString();
                    String DcDate = Convert.ToString(DtGrn.Rows[i]["DCDate"].ToString());
                    if (DcDate.ToString() == "")
                    {
                        GrdGRN.Rows[i].Cells[3].Value = "";
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                    }
                    GrdGRN.Rows[i].Cells[4].Value = DtGrn.Rows[i]["BillNo"].ToString();
                    String BillDate = Convert.ToString(DtGrn.Rows[i]["BillDate"].ToString());
                    if (BillDate.ToString() == "")
                    {
                        GrdGRN.Rows[i].Cells[5].Value = "";
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells[5].Value = Convert.ToDateTime(BillDate).ToString("dd/MM/yyyy");
                    }
                    GrdGRN.Rows[i].Cells[6].Value = DtGrn.Rows[i]["MaterialCode"].ToString();
                    GrdGRN.Rows[i].Cells[7].Value = DtGrn.Rows[i]["MaterialName"].ToString();
                    GrdGRN.Rows[i].Cells[8].Value = DtGrn.Rows[i]["ReceivedQty"].ToString();
                    GrdGRN.Rows[i].Cells[9].Value = DtGrn.Rows[i]["UOM"].ToString();
                    GrdGRN.Rows[i].Cells[10].Value = DtGrn.Rows[i]["Rate"].ToString();
                    GrdGRN.Rows[i].Cells[11].Value = DtGrn.Rows[i]["PoNo"].ToString();
                    GrdGRN.Rows[i].Cells[12].Value = DtGrn.Rows[i]["RejectQty"].ToString();
                    GrdGRN.Rows[i].Cells[13].Value = DtGrn.Rows[i]["ChkInKgs"].ToString();
                }
            }
        }


        public void DisplayItemDetails(String Type3, String VoucheNo)
        {
            DtItems = BL.SelectPurDetailsCapital(VoucheNo, "SelectBill", "", "", "", "","","");
            if (DtItems.Rows.Count > 0)
            {
                GrdBill.Rows.Clear();
                for (int i = 0; i < DtItems.Rows.Count; i++)
                {
                    GrdBill.Rows.Add();
                    GrdBill.Rows[i].Cells[0].Value = DtItems.Rows[i]["MaterialCode"].ToString();
                    GrdBill.Rows[i].Cells[1].Value = DtItems.Rows[i]["MaterialName"].ToString();
                    GrdBill.Rows[i].Cells[2].Value = DtItems.Rows[i]["ReceivedQty"].ToString();
                    GrdBill.Rows[i].Cells[3].Value = DtItems.Rows[i]["Rate"].ToString();
                    GrdBill.Rows[i].Cells[4].Value = DtItems.Rows[i]["Amount"].ToString();
                    GrdBill.Rows[i].Cells[5].Value = DtItems.Rows[i]["DifferentAmount"].ToString();
                    GrdBill.Rows[i].Cells[6].Value = DtItems.Rows[i]["DiscountPerchentage"].ToString();
                    GrdBill.Rows[i].Cells[7].Value = DtItems.Rows[i]["DiscountAmount"].ToString();
                    GrdBill.Rows[i].Cells[9].Value = DtItems.Rows[i]["EdPerchentage"].ToString();
                    GrdBill.Rows[i].Cells[8].Value = DtItems.Rows[i]["EdAmount"].ToString();
                    GrdBill.Rows[i].Cells[10].Value = DtItems.Rows[i]["CessPerchentage"].ToString();
                    GrdBill.Rows[i].Cells[11].Value = DtItems.Rows[i]["CessAmount"].ToString();
                    GrdBill.Rows[i].Cells[12].Value = DtItems.Rows[i]["ShCessPerchentage"].ToString();
                    GrdBill.Rows[i].Cells[13].Value = DtItems.Rows[i]["ShCessAmount"].ToString();
                    GrdBill.Rows[i].Cells[14].Value = DtItems.Rows[i]["OtherCharges"].ToString();
                    GrdBill.Rows[i].Cells[15].Value = DtItems.Rows[i]["TaxType"].ToString();
                    GrdBill.Rows[i].Cells[16].Value = DtItems.Rows[i]["TaxPerchentage"].ToString();
                    GrdBill.Rows[i].Cells[17].Value = DtItems.Rows[i]["TaxAmount"].ToString();
                    GrdBill.Rows[i].Cells[18].Value = DtItems.Rows[i]["ServiceTaxPerchentage"].ToString();
                    GrdBill.Rows[i].Cells[19].Value = DtItems.Rows[i]["ServiceTaxAmount"].ToString();
                    GrdBill.Rows[i].Cells[20].Value = DtItems.Rows[i]["InKgsQty"].ToString();
                    GrdBill.Rows[i].Cells[21].Value = DtItems.Rows[i]["Inputineligible"].ToString();
                    GrdBill.Rows[i].Cells[22].Value = DtItems.Rows[i]["ServiceValue"].ToString();
                }
            }
        }

        public void DisplayAccountDetails(String Type4, String VoucheNo)
        {
            DataTable DtAcc = new DataTable();
            DtAcc = BL.SelectPurDetailsCapital(VoucheNo, "SelectAccount", "", "", "", "","","");
            if (DtAcc.Rows.Count > 0)
            {
                GrdAccount.Rows.Clear();
                for (int i = 0; i < DtAcc.Rows.Count; i++)
                {
                    GrdAccount.Rows.Add();
                    GrdAccount.Rows[i].Cells[0].Value = DtAcc.Rows[i]["ByTo"].ToString();
                    GrdAccount.Rows[i].Cells[1].Value = DtAcc.Rows[i]["AccountCode"].ToString();
                    GrdAccount.Rows[i].Cells[2].Value = DtAcc.Rows[i]["AccountName"].ToString();
                    GrdAccount.Rows[i].Cells[3].Value = DtAcc.Rows[i]["Debit"].ToString();
                    GrdAccount.Rows[i].Cells[4].Value = DtAcc.Rows[i]["Credit"].ToString();
                }
            }
        }

        public void DisplayDtSupplier(String SuppCode)
        {
            if (CmbGRN.Text == "With GRN")
            {
                String com;
                com = TxtPartyCode.Text;
                DataTable dst = new DataTable();
                SqlConnection con1 = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select a.* from viwPurchaseBillGrnAsset ('" + TxtLocationCode.Text + "' , '" + TxtPartyCode.Text + "') a,Tbl_ItemHd b where a.ItemCode=b.ItemCode  and b.MainGroup IN ('AS','HT','SP','FA','GE','EQ','TO') and SUBSTRING(a.grnno,len(a.grnno)-8,9)='" + MdlAuto.StrAccYear + "'", con1);
                SDA.Fill(DS);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    GrdGRN.Rows.Clear();

                    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                    {
                        GrdGRN.Rows.Add();
                        GrdGRN.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["GRNNo"].ToString();
                        //if (Convert.ToString(DS.Tables[0].Rows[i]["GrnDate"]) == "")
                        //{
                        //    GrdGRN.Rows[i].Cells[2].Value = "";
                        //}
                        //else
                        //{
                        //    GrdGRN.Rows[i].Cells[2].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        //}
                        string strDcNo = "";
                        string strDcDate = "";
                        strDcNo = SW.SWGet_Name("DcNo", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                        strDcDate = SW.SWGet_Name("DcDate", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                        if (strDcNo == "")
                        {
                            strDcNo = SW.SWGet_Name("BillNo", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                            strDcDate = SW.SWGet_Name("BillDate", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                        }

                        GrdGRN.Rows[i].Cells[2].Value = strDcNo;
                        if (Convert.ToString(strDcDate) == "")
                        {
                            GrdGRN.Rows[i].Cells[3].Value = "";
                        }
                        else
                        {
                            GrdGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(strDcDate).ToString("dd/MM/yyyy");
                        }



                        //GrdGRN.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["GRNNo"].ToString();
                        GrdGRN.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdGRN.Rows[i].Cells[7].Value = SW.SWGet_Name("ItemName", "ViwAccountItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        GrdGRN.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                        GrdGRN.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdGRN.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdGRN.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["PoNo"].ToString();

                        //if (CmbPartyType.Text == "SubContractor")
                        //{
                        //    String OperationCode = "", PartCode = "", InKGs = "0";
                        //    Double Weight = 0.00;
                        //    OperationCode = SW.SWGet_Name("OpCode", "Tbl_FlowProcessDt", "RetItemCode", TheReader["MaterialCode"].ToString());
                        //    PartCode = SW.SWGet_Name("PartCode", "Tbl_FlowProcessDt", "RetItemCode", TheReader["MaterialCode"].ToString());
                        //    InKGs = SW.SWGetTblFld("ReturnInKgs", "Tbl_SubOpMap", "SubContractCode", TxtPartyCode.Text, "PartNo", PartCode, "OperationCode", OperationCode);

                        //    con1 = SW.SwotConnection();
                        //    con1.Open();
                        //    cmd = new SqlCommand("select COUNT(*) as Count from Tbl_FlowProcessDt where RetItemCode  ='" + TheReader["MaterialCode"].ToString() + "'", con1);
                        //    SqlDataReader TheReader1 = cmd.ExecuteReader();
                        //    while (TheReader1.Read())
                        //    {
                        //        Cnt = Convert.ToInt16(TheReader1["Count"].ToString());
                        //    }
                        //    if (Cnt == 0)
                        //    {
                        //        Weight = 0.00;
                        //    }
                        //    else
                        //    {
                        //        Weight = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", TheReader["MaterialCode"].ToString()));
                        //    }
                        //    if (InKGs == "1")
                        //    {
                        //        GrdGRN.Rows[row].Cells[8].Value = Convert.ToDouble(TheReader["Qty"].ToString()) * Weight;
                        //        GrdGRN.Rows[row].Cells[9].Value = "KGS";
                        //        string PartNo = TheReader["MaterialCode"].ToString();
                        //        string[] Part;
                        //        Part = PartNo.Split("-".ToCharArray());
                        //        GrdGRN.Rows[row].Cells[10].Value = SW.SWGetTblFld("RateInKgs", "Tbl_SubOpMap", "SubContractCode", TxtPartyCode.Text, "PartNo", PartCode, "OperationCode", OperationCode);
                        //    }
                        //    else
                        //    {
                        //        GrdGRN.Rows[row].Cells[8].Value = TheReader["Qty"].ToString();
                        //        GrdGRN.Rows[row].Cells[9].Value = TheReader["Uom"].ToString();
                        //        string PartNo = TheReader["MaterialCode"].ToString();
                        //        string[] Part;
                        //        Part = PartNo.Split("-".ToCharArray());
                        //        GrdGRN.Rows[row].Cells[10].Value = SW.SWGet_SumQtyTwo("Rate", "Tbl_SCPoOp", "PONo", TheReader["PurchaseOrdNo"].ToString(), "PartNo", Part[0]);
                        //    }
                        //}
                        //else
                        //{
                        //    GrdGRN.Rows[row].Cells[8].Value = TheReader["Qty"].ToString();
                        //    GrdGRN.Rows[row].Cells[9].Value = TheReader["Uom"].ToString();
                        //}
                        //if (CmbPartyType.Text == "Supplier")
                        //{
                        //    String GnPurMat = "";
                        //    GnPurMat = SW.SWGet_Name("MaterialCode", "Tbl_GeneralMaterial", "MaterialCode", DS.Tables[0].Rows[i]["MaterialCode"].ToString());
                        //    if (GnPurMat != "")
                        //    {
                        //        GrdGRN.Rows[i].Cells[10].Value = SW.SWGetTblFld("Rate", "ViwGnSupPoAmd", "SupCode", SuppCode, "PoNo", DS.Tables[0].Rows[i]["PurchaseOrdNo"].ToString(), "MatCode", DS.Tables[0].Rows[i]["MaterialCode"].ToString());
                        //    }
                        //    else
                        //    {
                        //        GrdGRN.Rows[i].Cells[10].Value = SW.SWGetTblFld("Rate", "ViwSupPoAmd", "SupCode", SuppCode, "PoNo", DS.Tables[0].Rows[i]["PurchaseOrdNo"].ToString(), "MatCode", DS.Tables[0].Rows[i]["MaterialCode"].ToString());
                        //    }
                        //}
                        //GrdGRN.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["PurchaseOrdNo"].ToString();
                    }
                }
                con1.Close();

                //for (int i = 0; i < GrdGRN.RowCount - 1; i++)
                //{
                //    String GnPurMat = "";
                //    GnPurMat = SW.SWGet_Name("MaterialCode", "Tbl_GeneralMaterial", "MaterialCode", Convert.ToString(GrdGRN.Rows[i].Cells[6].Value));
                //    //String com;
                //    com = TxtPartyCode.Text;
                //    //DataTable dst = new DataTable();
                //    SqlConnection con2;
                //    con2 = SW.SwotConnection();
                //    con2.Open();
                //    if (CmbPartyType.Text == "Supplier")
                //    {
                //        if (GnPurMat != "")
                //        {
                //            cmd = new SqlCommand("select DCNo,DCDate,BillNo,BillDate  from Tbl_GnSupGrnHd where GoodsReceiptNo='" + GrdGRN.Rows[i].Cells[1].Value + "'", con2);
                //        }
                //        else
                //        {
                //            cmd = new SqlCommand("select DCNo,DCDate,BillNo,BillDate  from Tbl_SupGrnHd where GoodsReceiptNo='" + GrdGRN.Rows[i].Cells[1].Value + "'", con2);
                //        }
                //    }
                //    else
                //    {
                //        cmd = new SqlCommand("select SCDcNo as DCNo,SCDcDate as DCDate,BillNo,BillDate  from Tbl_SCGrnHd where SCGrnNo='" + GrdGRN.Rows[i].Cells[1].Value + "'", con2);
                //    }
                //    TheReader = cmd.ExecuteReader();

                //    while (TheReader.Read())
                //    {
                //        GrdGRN.Rows[i].Cells[2].Value = Convert.ToString(TheReader["DCNo"]);
                //        if (Convert.ToString(TheReader["DCDate"]) == "")
                //        {
                //            GrdGRN.Rows[i].Cells[3].Value = "";
                //        }
                //        else
                //        {
                //            GrdGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(TheReader["DCDate"]).ToString("dd/MM/yyyy");
                //        }
                //        GrdGRN.Rows[i].Cells[4].Value = Convert.ToString(TheReader["BillNo"]);
                //        if (Convert.ToString(TheReader["BillDate"]) == "")
                //        {
                //            GrdGRN.Rows[i].Cells[5].Value = "";
                //        }
                //        else
                //        {
                //            GrdGRN.Rows[i].Cells[5].Value = Convert.ToDateTime(TheReader["BillDate"]).ToString("dd/MM/yyyy");
                //        }
                //    }
                //    TheReader.Close();
                //    con2.Close();
                //}
                // MessageBox.Show("Process Completed", SW.strCompanyName);
            }
            //if (CmbPartyType.Text == "SubContractor")
            //{
            //    TxtTDSPer.Text = SW.SWGet_Name("TDSPer", "Tbl_SubContHd", "SubContCode", TxtPartyCode.Text);
            //}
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
            try
            {
                Callsearch("Type");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                FrmV.Show(this);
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

        private void TxtPurchBillType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Type");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                    if (CmbGRN.Text != "")
                    {
                        //if (CmbPartyType.Text == "Supplier")
                        //{
                        Callsearch("SuppPo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                        FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    if (CmbPartyType.Text == "SubContractor")
                        //    {
                        //        Callsearch("SubConPo");
                        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapital");
                        //        FrmV.Show(this);
                        //    }
                        //}
                    }
                    else
                    {
                        MessageBox.Show("select GRN Type and Party Type");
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

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbGRN.Text != "")
                {
                    //if (CmbPartyType.Text == "Supplier")
                    //{
                    Callsearch("SuppPo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                    //}
                    //else
                    //{
                    //    Callsearch("SubConPo");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapital");
                    //    FrmV.Show(this);
                    //    e.Handled = true;
                    //}
                }
                else
                {
                    MessageBox.Show("select GRN Type and Party Type");
                }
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
                if (CmbGRN.Text != "")
                {
                    //if (CmbPartyType.Text == "Supplier")
                    //{
                    Callsearch("SuppPo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
                    //}
                    //else
                    //{
                    //    Callsearch("SubConPo");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapital");
                    //    FrmV.Show(this);
                    //}
                }
                else
                {
                    MessageBox.Show("select GRN Type and Party Type");
                }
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
                    LblBillHelp.Visible = true;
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
                //GridCalculate();
                //SubTotal();
                //if (CmbPurBillType.Text == "Dealer")
                //{
                //    GrdBill.CurrentRow.Cells[7].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[9].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[11].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[13].ReadOnly = false;
                //    GrdBill.CurrentRow.Cells[17].ReadOnly = false;
                //    TxtDiscountAmt.ReadOnly = false;
                //    TxtPackingForwardingAmt.ReadOnly = false;
                //    TxtEdAmount.ReadOnly = false;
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
                //    TxtEdAmount.ReadOnly = true;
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
                LblBillHelp.Visible = false;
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
                //GridCalculate();
                //SubTotal();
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
            if (TxtInputInEligPer.Text == "") TxtInputInEligPer.Text = "0.00";
            if (TxtDiscountPer.Text == "") TxtDiscountPer.Text = "0.00";
            if (TxtDiscountAmt.Text == "") TxtDiscountAmt.Text = "0.00";
            if (TxtPackingForwardingPercent.Text == "") TxtPackingForwardingPercent.Text = "0.00";
            if (TxtPackingForwardingAmt.Text == "") TxtPackingForwardingAmt.Text = "0.00";
            if (TxtShCessPer.Text == "") TxtShCessPer.Text = "0.00";
            if (TxtShCessAmt.Text == "") TxtShCessAmt.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (txtEdTaxPer.Text == "") txtEdTaxPer.Text = "0.00";
            if (TxtEdAmount.Text == "") TxtEdAmount.Text = "0.00";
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

            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
            if (txtTdsAdvance.Text == "") txtTdsAdvance.Text = "0.00";
            if (txttransporter.Text == "") txttransporter.Text = "0.00";
            if (txtMaterial.Text == "") txtMaterial.Text = "0.00";
            if (txtOthers.Text == "") txtOthers.Text = "0.00";
            if (TxtTdsServiceTax.Text == "") TxtTdsServiceTax.Text = "0.00";

            if (txtTaxableValue.Text == "") txtTaxableValue.Text = "0.00";
            if (txtProviderPer.Text == "") txtProviderPer.Text = "0.00";
            if (txtProviderValue.Text == "") txtProviderValue.Text = "0.00";
            if (txtReceipientPer.Text == "") txtReceipientPer.Text = "0.00";
            if (txtReceipientValue.Text == "") txtReceipientValue.Text = "0.00";
            if (txtTaxablePer.Text == "") txtTaxablePer.Text = "0.00";

            if (txtServiceTaxPer.Text == "") txtServiceTaxPer.Text = "0.00";
            if (txtServiceTaxValue.Text == "") txtServiceTaxValue.Text = "0.00";
            if (txtSerCessPer.Text == "") txtSerCessPer.Text = "0.00";
            if (txtSerCessValue.Text == "") txtSerCessValue.Text = "0.00";
            if (txtSerShPer.Text == "") txtSerShPer.Text = "0.00";
            if (txtSerShValue.Text == "") txtSerShValue.Text = "0.00";

            if (TxtTDSPer.Text == "") TxtTDSPer.Text = "0.00";
            if (TxtTDSAmt.Text == "") TxtTDSAmt.Text = "0.00";
            if (TxtSCAmt.Text == "") TxtSCAmt.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtOtherCharge.Text == "") TxtOtherCharge.Text = "0.00";
            if (TxtTotTax.Text == "") TxtTotTax.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (txtInputineligible.Text == "") txtInputineligible.Text = "0.00";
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
            txtEdTaxPer.Text = "0.00";
            TxtEdAmount.Text = "0.00";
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
            txtAdditionalAmount.Text = "0.00";
        }

        private void GridCalculateNetTotal()
        {
            if (TxtInputInEligPer.Text == "") TxtInputInEligPer.Text = "0.00";
            if (StrAction != "View")
            {
                //   Digit();
                double pfamttotal = 0;
                int intCount = 0;
                for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    if (GrdBill.Rows[i].Cells[0].Value != null)
                    {
                        intCount = intCount + 1;
                    }
                }
                if (Convert.ToDouble(TxtPackingForwardingAmt.Text) > 0)
                {
                    pfamttotal = Convert.ToDouble(TxtPackingForwardingAmt.Text) / intCount;
                }
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdBill.Rows[i].Cells[6].Value) >= 0.00)
                    {
                        Double DisPer = Convert.ToDouble(GrdBill.Rows[i].Cells[6].Value);
                        Double DisAmt = DisPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value)) / 100);
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value) == STCOM.STRndFormatNo(DisAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value) == 0)
                        //{
                        GrdBill.Rows[i].Cells[7].Value = STCOM.STRndFormatNo(DisAmt, 0).ToString();
                        //}
                    }

                    if (Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) >= 0.00)
                    {
                        Double Edper = Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value);
                        Double Ed = Edper * (((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + pfamttotal) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) == STCOM.STRndFormatNo(Ed, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value) == 0)
                        //{
                        GrdBill.Rows[i].Cells[8].Value = STCOM.STRndFormatNo(Ed, 0).ToString();
                        //}
                    }
                    if (Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value) >= 0.00)
                    {
                        Double Cessper = Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value);
                        Double CessAmt = Cessper * ((Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value)) / 100);
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) == STCOM.STRndFormatNo(CessAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) == 0)
                        //{
                        GrdBill.Rows[i].Cells[11].Value = STCOM.STRndFormatNo(CessAmt, 0).ToString();
                        //}
                    }

                    if (Convert.ToDouble(GrdBill.Rows[i].Cells[12].Value) >= 0.00)
                    {
                        Double SHper = Convert.ToDouble(GrdBill.Rows[i].Cells[12].Value);
                        Double ShAmt = SHper * (Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) / 100);
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) == STCOM.STRndFormatNo(ShAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) == 0)
                        //{
                        GrdBill.Rows[i].Cells[13].Value = STCOM.STRndFormatNo(ShAmt, 0).ToString();
                        //}
                    }
                    if (Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value) >= 0.00)
                    {
                        Double TaxPer = Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value);
                        Double TaxAmt = TaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) == STCOM.STRndFormatNo(TaxAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) == 0)
                        //{
                        GrdBill.Rows[i].Cells[17].Value = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                        //}
                    }

                    if (Convert.ToDouble(TxtInputInEligPer.Text) >= 0)
                    {
                        Double InTaxPer = Convert.ToDouble(TxtInputInEligPer.Text);
                        Double InTaxAmt = InTaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) == STCOM.STRndFormatNo(TaxAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) == 0)
                        //{
                        GrdBill.Rows[i].Cells[21].Value = STCOM.STRndFormatNo(InTaxAmt, 2).ToString();
                        //}
                    }

                    if (Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value) >= 0.00)
                    {
                        Double SerTaxPer = Convert.ToDouble(GrdBill.Rows[0].Cells[18].Value);
                        Double SerTaxAmt = SerTaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value)) / 100);
                        GrdBill.Rows[i].Cells[19].Value = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                    }
                }
                Double NetAmt = 0, TotTax = 0;
                if (TxtOtherCharge.Text == "")
                {
                    TxtOtherCharge.Text = "0.00";
                }

                if (TxtOcAmt.Text == "")
                {
                    TxtOcAmt.Text = "0.00";
                }
                    NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(txtInputineligible.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                
                TxtNetTot.Text = NetAmt.ToString();
                TxtRndAmt.Text = NetAmt.ToString();
                TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                //TxtTotTax.Text = TotTax.ToString();
                //}
            }
        }

        private void CalculateNetTotal()
        {
            Digit();
            Double NetAmt = 0.00, TotTax;
            try
            {
                if (txtInputineligible.Text == "")
                {
                    txtInputineligible.Text = "0.00";
                }
                if (StrAction != "View")
                {
                    Digit();
                    txtServiceValue.Text = txtTotalSerValue.Text;
                    dt = BL.SelectPurDetailsCapital(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "","","");
                    if (txtServiceValue.Text != "")
                    {
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                            {
                                txtTaxablePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                                txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                            }
                            else
                            {
                                txtTaxablePer.Text = "0.00";
                                txtTaxableValue.Text = (Convert.ToDouble(txtServiceTaxValue.Text)).ToString();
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
                                txtReceipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                                txtReceipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                            }
                            else
                            {
                                txtReceipientPer.Text = "0.00";
                                txtReceipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                            }

                        }
                    }

                    if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                    {
                        SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                        ////////////

                        //if (TxtDiscountPer.Text != "0.00")
                        //{
                        //    Double DisPer = Convert.ToDouble(TxtDiscountPer.Text);
                        //    Double DisAmt = DisPer * ((Convert.ToDouble(txtTotGoodsValue.Text)) / 100);
                        //    TxtDiscountAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                        //}

                        /*if (TxtPackingForwardingPercent.Text != "0.00")
                        {
                            Double PFPer = Convert.ToDouble(TxtPackingForwardingPercent.Text);
                            Double PFAmt = PFPer * ((Convert.ToDouble(txtTotGoodsValue.Text)) / 100);
                            TxtPackingForwardingAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                        }*/


                        if (txtServiceTaxPer.Text != "0.00")
                        {
                            float SerTaxper = float.Parse(txtServiceTaxPer.Text);
                            Double SerTaxAmt = 0;
                            if (CboSerTaxApplicable.Text == "YES")
                            {
                                //SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtProviderValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                               // SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtProviderValue.Text)) / 100);
                                SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtProviderValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            }
                            else
                            {
                               // SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtServiceValue.Text)) / 100);
                                SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            }
                           
                            if (ChkRndServiceTax.Checked == true)
                            {
                                txtServiceTaxValue.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                            }
                            else
                            {
                                txtServiceTaxValue.Text = STCOM.STRndFormatNo(SerTaxAmt, 2).ToString();
                            }
                        }
                        /*if (txtSerCessPer.Text != "0.00")
                        {
                            float SerCessper = float.Parse(txtSerCessPer.Text);
                            Double SerCessAmt = SerCessper * ((Convert.ToDouble(txtServiceTaxValue.Text)) / 100);

                            if (ChkRndServiceTax.Checked == true)
                            {
                                txtSerCessValue.Text = STCOM.STRndFormatNo(SerCessAmt, 0).ToString();
                            }
                            else
                            {
                                txtSerCessValue.Text = STCOM.STRndFormatNo(SerCessAmt, 2).ToString();
                            }
                        }

                        if (txtSerShPer.Text != "0.00")
                        {
                            float SerSHper = float.Parse(txtSerShPer.Text);
                            Double SerShAmt = SerSHper * ((Convert.ToDouble(txtServiceTaxValue.Text)) / 100);

                            if (ChkRndServiceTax.Checked == true)
                            {
                                txtSerShValue.Text = STCOM.STRndFormatNo(SerShAmt, 0).ToString();
                            }
                            else
                            {
                                txtSerShValue.Text = STCOM.STRndFormatNo(SerShAmt, 2).ToString();
                            }
                        }

                        if (txtEdTaxPer.Text != "0.00")
                        {
                            float SerTaxper = float.Parse(txtEdTaxPer.Text);
                            Double SerTaxAmt = 0;
                            if (chkForward.Checked == true)
                            {
                                SerTaxAmt = SerTaxper * (((Convert.ToDouble(txtTotGoodsValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            }
                            else
                            {
                                SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtTotGoodsValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            }
                          
                            if (ChkRndED.Checked == true)
                            {
                                TxtEdAmount.Text = STCOM.STRndFormatNo(SerTaxAmt,0).ToString();
                            }
                            else
                            {
                                TxtEdAmount.Text = STCOM.STRndFormatNo(SerTaxAmt, 2).ToString();
                            }
                        }

                        if (TxtCessPer.Text != "0.00")
                        {
                            float Cessper = float.Parse(TxtCessPer.Text);
                            Double CessAmt = Cessper * ((Convert.ToDouble(TxtEdAmount.Text)) / 100);
                            if (ChkRndED.Checked == true)
                            {
                                TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt,0).ToString();
                            }
                            else
                            {
                                TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                            }

                        }

                        if (TxtShCessPer.Text != "0.00")
                        {
                            float SHper = float.Parse(TxtShCessPer.Text);
                            Double ShAmt = SHper * ((Convert.ToDouble(TxtEdAmount.Text)) / 100);
                            if (ChkRndED.Checked == true)
                            {
                                TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt,0).ToString();
                            }
                            else
                            {
                                TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                            }
                        }

                        if (TxtSTPer.Text != "0.00")
                        {
                            float TaxPer = float.Parse(TxtSTPer.Text);
                            Double TaxAmt = 0;

                            if (ChkServiceValue.Checked == true)
                            {
                                //TaxAmt = TaxPer * ((Convert.ToDouble(txtServiceValue.Text)) / 100);
                                 TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                            }
                            else
                            {
                                if (chkForward.Checked == true)
                                {
                                    TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                                }
                                else
                                {
                                    TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                                }
                                TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                            }
                        }*/

                        if (TxtInputInEligPer.Text != "0.00")
                        {
                            float InTaxPer = float.Parse(TxtInputInEligPer.Text);
                            Double InTaxAmt = 0;

                            if (ChkServiceValue.Checked == true)
                            {
                                //TaxAmt = TaxPer * ((Convert.ToDouble(txtServiceValue.Text)) / 100);
                                //txtInputineligible.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                            }
                            else
                            {
                                if (chkForward.Checked == true)
                                {
                                    InTaxAmt = InTaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                                }
                                else
                                {
                                    InTaxAmt = InTaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                                }
                                txtInputineligible.Text = STCOM.STRndFormatNo(InTaxAmt, 0).ToString();
                            }
                        }
                        txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(TxtTdsServiceTax.Text)).ToString();
                       // txtTdsValue.Text = (Convert.ToDouble(txtTotGoodsValue.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(TxtTdsServiceTax.Text)).ToString();
                        //txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(txtAdditionalAmount.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)).ToString();
                       /* txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)).ToString();

                        if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                        {
                            txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                        {
                            txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                        }
                        if (Convert.ToDouble(txttransporter.Text) > 0)
                        {
                            txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txttransporter.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtMaterial.Text) > 0)
                        {
                            txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtMaterial.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtOthers.Text) > 0)
                        {
                            txtTdsValue.Text = ((Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)) - Convert.ToDouble(txtOthers.Text)).ToString();
                        }*/
                        
                        

                        //if (TxtTDSPer.Text != "0.00")
                        //{
                        //    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                        //    {
                        //        if (ChkTdsWithoutservice.Checked == true)
                        //        {
                        //            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                        //        }
                        //        else
                        //        {
                        //            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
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
                        //}

                        if ((TxtTDSPer.Text != "0.00") && (TxtTDSPer.Text != ""))
                        {
                            if (ChkTdsWithoutservice.Checked == true)
                            {
                                TxtTdsServiceTax.Text = (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)).ToString();
                                TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text))) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                            }
                            else
                            {
                                TxtTdsServiceTax.Text = "0.00";
                                TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                            }
                        }

                        /*                    
                        if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                        {
                            NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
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
                        TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                        TxtTotTax.Text = TotTax.ToString();
                        */

                       // NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(txtInputineligible.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(txtInputineligible.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text));
                        

                        TxtNetTot.Text = NetAmt.ToString();
                        //TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text));
                        //TxtTotTax.Text = TotTax.ToString();

                        if (ChkRndAmt.Checked == true)
                        {
                            TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                        }
                        else
                        {
                            TxtRndAmt.Text = NetAmt.ToString();
                        }
                        //if (ChkRoundTax.Checked == true)
                        //{
                        //    TxtTotTax.Text = STCOM.STRndFormatNo(TotTax, 0).ToString();
                        //}
                        //else
                        //{
                        //    TxtTotTax.Text = TotTax.ToString();
                        //}

                        int intCount = 0;
                        double dblFreightTotal = 0;
                        double dblOtherCharges = 0;
                        double pfamttotal = 0;
                        for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                        {
                            if (GrdBill.Rows[i].Cells[0].Value != null)
                            {
                                intCount = intCount + 1;
                            }
                        }
                        if (Convert.ToDouble(TxtPackingForwardingAmt.Text) > 0)
                        {
                            pfamttotal = Convert.ToDouble(TxtPackingForwardingAmt.Text) / intCount;
                        }
                        if (Convert.ToDouble(TxtFreight.Text) > 0)
                        {
                            dblFreightTotal = Convert.ToDouble(TxtFreight.Text) / intCount;
                        }
                        if (Convert.ToDouble(TxtOtherCharge.Text) > 0)
                        {
                            dblOtherCharges = Convert.ToDouble(TxtOtherCharge.Text) / intCount;
                        }
                        //double dblDiscountAmount = 0;
                        //dblDiscountAmount = Convert.ToDouble(TxtDiscountAmt.Text);


                        /*for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                        {
                            for (int j = 0; j < GrdAccount.Rows.Count - 1; j++)
                            {
                                if (GrdBill.Rows[i].Cells[0].Value.ToString() == GrdAccount.Rows[j].Cells[1].Value.ToString())
                                {
                                    GrdAccount.Rows[j].Cells[0].Value = "BY";
                                    GrdAccount.Rows[j].Cells[1].Value = GrdBill.Rows[i].Cells[0].Value;
                                    GrdAccount.Rows[j].Cells[2].Value = GrdBill.Rows[i].Cells[1].Value;
                                    if ((chkSaleTaxEligible.Checked == false) && (chkEdEligible.Checked == false))
                                    {
                                        GrdAccount.Rows[j].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value));
                                    }
                                    else if ((chkSaleTaxEligible.Checked == false) && (chkEdEligible.Checked == true))
                                    {
                                        GrdAccount.Rows[j].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value));
                                    }
                                    else
                                    {
                                        GrdAccount.Rows[j].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value));
                                    }
                                }
                            }
                            //BillAmount();
                        }*/

                    }
                }
            }
            catch (Exception ex)
            {

                ex.Message.ToString();
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbGRN.Text == "")
                {
                    MessageBox.Show("select GRN and Party Type");
                }
                else
                {
                    dt = BL.SelectPurDetailsCapital("", "BtnProcess", "", "", "", "","","");
                    for (int i = 0; i < GrdGRN.Rows.Count - 1; i++)
                    {
                        if (Convert.ToInt16(GrdGRN.Rows[i].Cells[0].Value) == 1)
                        {
                            DataTable dtp = new DataTable();
                            dtp = BL.PurchBillInsCap(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, Convert.ToString(GrdGRN.Rows[i].Cells[6].Value), Convert.ToString(GrdGRN.Rows[i].Cells[8].Value),
                                Convert.ToString(GrdGRN.Rows[i].Cells[10].Value), Convert.ToInt16(i + 1));
                        }
                    }
                    DataTable dtcal = new DataTable();
                    dtcal = BL.SelectMatCalcCap();
                    if (dtcal.Rows.Count > 0)
                    {
                        GrdBill.Rows.Clear();
                        GrdAccount.Rows.Clear();
                        for (int i = 0; i < dtcal.Rows.Count; i++)
                        {
                            GrdBill.Rows.Add();
                            GrdBill.Rows[i].Cells[0].Value = dtcal.Rows[i]["ItemCode"].ToString();
                            GrdBill.Rows[i].Cells[1].Value = dtcal.Rows[i]["ItemName"].ToString();
                            GrdBill.Rows[i].Cells[2].Value = dtcal.Rows[i]["Qty"].ToString();
                            GrdBill.Rows[i].Cells[3].Value = dtcal.Rows[i]["Rate"].ToString();

                            DataTable DtAcc = new DataTable();
                            if (LState == VState)
                            {
                                DtAcc = BL.GetAccountLedgersAccount(dtcal.Rows[i]["ItemCode"].ToString(), 0, MdlAuto.StrAccYearNew, StateCode, 0);
                                if (DtAcc.Rows.Count > 0)
                                {
                                    GrdBill.Rows[i].Cells[25].Value = DtAcc.Rows[0]["Taxcode"].ToString();
                                    GrdBill.Rows[i].Cells[9].Value = DtAcc.Rows[0]["Percentage"].ToString();
                                    GrdBill.Rows[i].Cells[23].Value = DtAcc.Rows[0]["CGSTCode"].ToString();
                                    GrdBill.Rows[i].Cells[24].Value = DtAcc.Rows[0]["SGSTCode"].ToString();
                                }
                                else
                                {
                                    GrdBill.Rows[i].Cells[14].Value = 0;
                                    GrdBill.Rows[i].Cells[23].Value = "";
                                    GrdBill.Rows[i].Cells[24].Value = "";
                                }
                            }
                            else
                            {
                                DtAcc = BL.GetAccountLedgersAccount(dtcal.Rows[i]["ItemCode"].ToString(), 1, MdlAuto.StrAccYearNew, StateCode, 0);
                                if (DtAcc.Rows.Count > 0)
                                {
                                    GrdBill.Rows[i].Cells[25].Value = DtAcc.Rows[0]["Taxcode"].ToString();
                                    GrdBill.Rows[i].Cells[13].Value = DtAcc.Rows[0]["Percentage"].ToString();
                                    GrdBill.Rows[i].Cells[23].Value = DtAcc.Rows[0]["IGSTCode"].ToString();
                                    GrdBill.Rows[i].Cells[24].Value = "";
                                }
                                else
                                {
                                    GrdBill.Rows[i].Cells[14].Value = 0;
                                    GrdBill.Rows[i].Cells[23].Value = "";
                                    GrdBill.Rows[i].Cells[24].Value = "";
                                }
                            }
                            GridCalculate();
                            //GridCalculateNetTotal();
                            CalculateNetTotal();
                            GrdAccount.Rows.Add();
                            GrdAccount.Rows[i].Cells[0].Value = "BY";
                            GrdAccount.Rows[i].Cells[1].Value = dtcal.Rows[i]["ItemCode"].ToString();
                            GrdAccount.Rows[i].Cells[2].Value = dtcal.Rows[i]["ItemName"].ToString();
                            GrdAccount.Rows[i].Cells[3].Value = Convert.ToDouble(dtcal.Rows[i]["Qty"].ToString()) * Convert.ToDouble(dtcal.Rows[i]["Rate"].ToString());
                            GrdAccount.Rows[i].Cells[4].Value = "0.00";
                        
                            //double poRate, PoQty, DiffAmt;
                            //poRate = 0; PoQty = 0; DiffAmt = 0;
                            //poRate = Convert.ToDouble(SW.SWGet_Name("Rate", "Tbl_MatBillGrn", "MatCode", Convert.ToString(GrdBill.Rows[i].Cells[0].Value)));
                            //PoQty = Convert.ToDouble(SW.SWGet_Name("RecQty", "Tbl_MatBillGrn", "MatCode", Convert.ToString(GrdBill.Rows[i].Cells[0].Value)));
                            //DiffAmt = PoQty * poRate;
                            //GrdBill.Rows[i].Cells[5].Value = DiffAmt.ToString();
                        }
                        //string strMainCode = "";
                        //string strSubCode = "";
                        //strMainCode = SW.SWGet_Name("MainGroup", "tbl_itemhd", "ItemCode", dtcal.Rows[0]["ItemCode"].ToString());
                        //strSubCode = SW.SWGet_Name("SubGroup", "tbl_itemhd", "ItemCode", dtcal.Rows[0]["ItemCode"].ToString());
                        //string strAccCode = "";
                        //string strAccName = "";
                        //if (strMainCode == "FG")
                        //{
                        //    strAccCode = SW.SWGet_NameThree("AccCode", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode,"Acchead","PURCHASE ACCOUNT");
                        //    strAccName = SW.SWGet_NameThree("AccName", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE ACCOUNT");
                        //}
                        //else
                        //{
                        //    strAccCode = SW.SWGet_NameTwo("AccCode", "tbl_account", "MainGroupCode", strMainCode,"Acchead","PURCHASE ACCOUNT");
                        //    strAccName = SW.SWGet_NameTwo("AccName", "tbl_account", "MainGroupCode", strMainCode,"Acchead","PURCHASE ACCOUNT");
                        //}
                        //if (strAccCode != "")
                        //{
                        //    GrdAccount.Rows[0].Cells[0].Value = "BY";
                        //    GrdAccount.Rows[0].Cells[1].Value = strAccCode;
                        //    GrdAccount.Rows[0].Cells[2].Value = strAccName;
                        //}
                    }
                }
                MessageBox.Show("Process Completed", SW.strCompanyName);
                GridCalculate();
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
                if (txtEdTaxPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtEdTaxPer.Text)))
                    {
                        txtEdTaxPer.Text = "";
                        txtEdTaxPer.Text = "";
                        txtEdTaxPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtEdTaxPer.Text), e);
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
                if (txtEdTaxPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtEdTaxPer.Text)))
                    {
                        txtEdTaxPer.Text = "";
                        txtEdTaxPer.Text = "";
                        txtEdTaxPer.Focus();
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
                TaxTot = Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                if (ChkRoundTax.Checked == true)
                {
                   // TxtTotTax.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                }
                else
                {
                    TaxTot = Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                    TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                    //TxtTotTax.Text = TaxTot.ToString();
                }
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
                if (txtTotalDiscount.Text == "") { txtTotalDiscount.Text = "0"; }

                if (CmbPurBillType.Text == "Dealer" || Convert.ToDouble(txtTotalDiscount.Text)==0)
                {
                    e.Handled = false;
                    SW.SWNumeric(TxtDiscountAmt.Text, e);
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

        private void TxtSerTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
                    TxtEdAmount.ReadOnly = false;
                }
                else
                {
                    TxtEdAmount.ReadOnly = true;
                }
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
                    SW.SWNumeric(TxtEdAmount.Text, e);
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
            Double _GridAmount, GrdDisAmt, GrdEdAmt, GrdCesAmt, GrdShAmt, GrdTaxAmt, GrdOCharAmt, GrdSerTaxAmt,GrdInEligAmt = 0;
            Double _Qty, _Rate, _Amount, _TotAmt, TotDisAmt, TotEDAmt, TotCessAmt, TotSHAmt, TotOthChar, TotTaxAmt, TotSerTaxAmt, TotinEligible;
            _TotAmt = 0; TotDisAmt = 0; GrdDisAmt = 0; GrdEdAmt = 0; GrdCesAmt = 0; GrdTaxAmt = 0; GrdOCharAmt = 0;
            GrdSerTaxAmt = 0; GrdShAmt = 0; TotEDAmt = 0; TotCessAmt = 0; TotSHAmt = 0; TotOthChar = 0; TotTaxAmt = 0;
            TotSerTaxAmt = 0; TotinEligible = 0;
            Double DisPer = 0, EdPer = 0, CessPer = 0, ShPer = 0, TaxPer = 0;
            String VatType = "";
            double pfamttotal = 0;
            int intCount = 0;
            for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
            {
                if (GrdBill.Rows[i].Cells[0].Value != null)
                {
                    intCount = intCount + 1;
                }
            }
            if (Convert.ToDouble(TxtPackingForwardingAmt.Text) > 0)
            {
                pfamttotal = Convert.ToDouble(TxtPackingForwardingAmt.Text) / intCount;
            }
            for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value);
                _Rate = Convert.ToDouble(GrdBill.Rows[i].Cells[3].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdBill.Rows[i].Cells[4].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);

                if (!string.IsNullOrEmpty(SW.SWGet_Name("serviceName", "Tbl_Service(NOLOCK)", "serviceCode", Convert.ToString(GrdBill.Rows[i].Cells[0].Value))))
                {
                    GrdBill.Rows[i].Cells[22].Value = Convert.ToDouble(_Amount);
                }
                //if (chkForward.Checked == true)
                //{
                //    _TotAmt = _TotAmt + _GridAmount + pfamttotal;
                //}
                //else
                //{
                _TotAmt = _TotAmt + _GridAmount;
                //}
                // GrdBill.Rows[i].Cells[5].Value = _TotAmt.ToString();

                TotDisAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[7].Value);
                //GrdBill.Rows[i].Cells[7].Value = Convert.ToDouble(TotDisAmt);
                GrdDisAmt = TotDisAmt + GrdDisAmt;

                //TotEDAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value);
                //GrdEdAmt = TotEDAmt + GrdEdAmt;

                //TotCessAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value);
                //GrdCesAmt = TotCessAmt + GrdCesAmt;
                //TotSHAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value);
                //GrdShAmt = TotSHAmt + GrdShAmt;

                TotOthChar = Convert.ToDouble(GrdBill.Rows[i].Cells[14].Value);
                //   GrdOCharAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[14].Value);
                GrdOCharAmt = TotOthChar + GrdOCharAmt;

                //TotTaxAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value);
                ////  GrdSerTaxAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[19].Value);
                //GrdTaxAmt = TotTaxAmt + GrdTaxAmt;

                TotinEligible = Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value);
                //  GrdSerTaxAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[19].Value);
                GrdInEligAmt = TotinEligible + GrdInEligAmt;

                TotSerTaxAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[19].Value);
                //  GrdTaxAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value);
                GrdSerTaxAmt = TotSerTaxAmt + GrdSerTaxAmt;

                TotinEligible = TotinEligible + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value);

                DisPer = Convert.ToDouble(GrdBill.Rows[0].Cells[6].Value);
                EdPer = Convert.ToDouble(GrdBill.Rows[0].Cells[9].Value);
                CessPer = Convert.ToDouble(GrdBill.Rows[0].Cells[10].Value);
                ShPer = Convert.ToDouble(GrdBill.Rows[0].Cells[12].Value);
                TaxPer = Convert.ToDouble(GrdBill.Rows[0].Cells[16].Value);
                VatType = Convert.ToString(GrdBill.Rows[0].Cells[15].Value);
            }
            SubTotal();
            TotDisAmt = GrdDisAmt;
            TotEDAmt = GrdEdAmt;
            TotCessAmt = GrdCesAmt;
            TotSHAmt = GrdShAmt;
            TotOthChar = GrdOCharAmt;
            TotSerTaxAmt = GrdSerTaxAmt;
            TotTaxAmt = GrdTaxAmt;
            TotinEligible = GrdInEligAmt;
            TotSerTaxAmt = GrdSerTaxAmt;
            TotSerTaxAmt = GrdEdAmt;
            TxtDiscountPer.Text = DisPer.ToString();
            //  txtEdTaxPer.Text = EdPer.ToString();
            // TxtCessPer.Text = CessPer.ToString();
            // TxtShCessPer.Text = ShPer.ToString();
            // TxtSTPer.Text = TaxPer.ToString();
            CmbSTType.Text = VatType.ToString();
            _TotAmt = _TotAmt + Convert.ToDouble(txtTotalSerValue.Text);
            //TxtGrandTot.Text = _TotAmt.ToString();
            TxtNetTot.Text = _TotAmt.ToString();
            if (TxtDiscountAmt.Text == "" || TxtDiscountAmt.Text =="0.00")
            {
                TxtDiscountAmt.Text = TotDisAmt.ToString();
            }
            //TxtCessAmt.Text = TotCessAmt.ToString();
            //TxtShCessAmt.Text = TotSHAmt.ToString();
            //TxtSTAmt.Text = TotTaxAmt.ToString();
            //txtInputineligible.Text = TotinEligible.ToString();
            if (TotOthChar > 0)
            {
                TxtOtherCharge.Text = TotOthChar.ToString();
            }
            //TxtEdAmount.Text = TotSerTaxAmt.ToString();
            //TxtEdAmount.Text = TotEDAmt.ToString();

            if (TxtOcAmt.Text != "")
            {
                if (TxtGrandTot.Text != "")
                {
                    if (TxtOcAmt.Text != "")
                    {

                        Double grdTotal = Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtOcAmt.Text);// + TotinEligible;
                           // TxtGrandTot.Text = grdTotal.ToString();
                        
                    }
                }
            }
            //GridCalculateNetTotal();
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
                //if (TxtDiscountPer.Text != "")
                //{
                //    if (SW.SWChkPercentage(Convert.ToDouble(TxtDiscountPer.Text)))
                //    {
                //        TxtDiscountPer.Text = "";
                //        TxtDiscountPer.Text = "";
                //        TxtDiscountPer.Focus();
                //    }
                //}
                //CalculateNetTotal();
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
                        TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                        TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                    }
                    else
                    {
                        TxtTDSAccCode.Text = "";
                        TxtTDSAccName.Text = "";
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
                    CalculateNetTotal();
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
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapital");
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
                        GridCalculate();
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    if (GrdBill.CurrentCell.ColumnIndex == 9)
                    {
                        Callsearch("GSTTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                        FrmV.Show(this);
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
            if (txtInputineligible.Text == "")
            {
                txtInputineligible.Text = "0.00";
            }
            if (TxtBillAmt.Text != "")
            {
                RndAmt = Convert.ToDouble(TxtRndAmt.Text);
                BillAmt = Convert.ToDouble(TxtBillAmt.Text);
               /// txtInputineligible.Text = (BillAmt - RndAmt).ToString();
                if (Convert.ToDouble(txtInputineligible.Text) > 0)
                {
                    double dblTotal = 0;
                    for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                    {
                        dblTotal = dblTotal + Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);
                    }
                    for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                    {
                        GrdBill.Rows[i].Cells[21].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) / dblTotal) * Convert.ToDouble(txtInputineligible.Text);
                    }
                    GrdAccount.Rows.Clear();
                    for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                    {
                        GrdAccount.Rows.Add();
                        GrdAccount.Rows[i].Cells[0].Value = "BY";
                        GrdAccount.Rows[i].Cells[1].Value = GrdBill.Rows[i].Cells[0].Value;
                        GrdAccount.Rows[i].Cells[2].Value = GrdBill.Rows[i].Cells[1].Value;
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value) * Convert.ToDouble(GrdBill.Rows[i].Cells[3].Value)) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value);
                        GrdAccount.Rows[i].Cells[4].Value = "0.00";
                    }
                }
                else
                {
                    txtInputineligible.Text = "0.00";
                }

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
                CalculateNetTotal();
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
                        GridCalculate();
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
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillCapHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                }
                else
                {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillCapHd", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillCapHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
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
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapital");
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
                TaxTot = Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                if (ChkRndED.Checked == true)
                {
                    TxtEdAmount.Text = SW.STRndFormatNo(Convert.ToDouble(TxtEdAmount.Text), 0).ToString();
                    TxtCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtCessAmt.Text), 0).ToString();
                    TxtShCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtShCessAmt.Text), 0).ToString();
                    TxtSTAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtSTAmt.Text), 0).ToString();
                    TxtDiscountAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtDiscountAmt.Text), 0).ToString();
                    TxtPackingForwardingAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtPackingForwardingAmt.Text), 0).ToString();
                }
                else
                {
                    // GridCalculate();
                   // GridCalculateNetTotal();
                }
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
                        GridCalculate();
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
                        GridCalculate();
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
                Digit();
                if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                    {
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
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
                    TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                    //TxtTotTax.Text = TotTax.ToString();

                    if (ChkRndAmt.Checked == true)
                    {
                        TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    }
                    else
                    {
                        TxtRndAmt.Text = NetAmt.ToString();
                    }

                    //if (ChkRoundTax.Checked == true)
                    //{
                    //    TxtTotTax.Text = STCOM.STRndFormatNo(TotTax, 0).ToString();
                    //}
                    //else
                    //{
                    //    TxtTotTax.Text = TotTax.ToString();
                    //}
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
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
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
                        TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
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

        private void FrmPurchesBillEntryCap_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdGRN);
                SW.SWGridColor(GrdBill);
                SW.SWGridColor(GrdAccount);
                SW.SWGridColor(GrdPurchaseBill);
                SW.SWGridColor(GrdCostCenter);
                SW.SWRowHeaderNo(GrdGRN);
                SW.SWRowHeaderNo(GrdBill);
                SW.SWRowHeaderNo(GrdPurchaseBill);
                SW.SWRowHeaderNo(GrdCostCenter);
                SW.SetFunctionalrights("Accounts","Asset Journal");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("");
                TxtPartyName.Focus();
                DTP1.Enabled = true;
                PnlCostCenter.Visible = false;
                TxtLocationCode.Focus();
                Digit();

                CboServiceType.Items.Clear();
                dt = BL.SelectPurDetailsCapital("", "ServiceTax", MdlAuto.StrAccYear, "", "", "","","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        CboServiceType.Items.Add(dt.Rows[i][0].ToString());
                    }
                }
                GrdAccount.Rows[0].Cells[0].Value = "BY";
                DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCentreCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCentreName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));


                ////////FOR GST LEDGERS//////////////


                DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));
                //  GrdAccount.Rows[0].Cells[0].Value = "BY";

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                CodeGen();
                chkSaleTaxEligible.Checked = false;
                chkEdEligible.Checked = false;
                ChkSerTaxEligible.Checked = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPurchesBillEntryCap_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPurchesBillEntryCap_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts","Asset Journal");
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
                    //BillAmount();
                    StrAction = "Save";
                    if (TxtVoucherNo.Text == "")
                    {
                        MessageBox.Show("Voucher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtVoucherNo.Focus();
                    }
                    if (TxtVoucherDate.Text == "")
                    {
                        MessageBox.Show("Voucher Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    else if (Convert.ToDouble(txtBillDiffAmt.Text)>0)
                    {
                        MessageBox.Show("Bill Diffrent Amount Should be a Zero", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtVoucherNo.Focus();
                    }

                    else
                    {
                        if (CmbGRN.Text == "With GRN")
                        {
                            GrdGRN.Tag = "OSSOOOSSNOOOOO";
                        }
                        else if (CmbGRN.Text == "Without GRN")
                        {
                            GrdGRN.Tag = "OOOOOOOOOOOOOO";
                        }
                        if (ChkInnerQtyNew() == false)
                        {
                            return;
                        }
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdGRN))
                            {
                                if (SW.SWGridValidate(GrdBill))
                                {
                                    if (SW.SWGridValidate(GrdAccount))
                                    {
                                        if (SW.ChkRepeatData("Tbl_PurchaseBillCapHd", "VoucherNo", TxtVoucherNo.Text + "/" + TxtAccountYear.Text))
                                        {
                                            if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                            if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
                                            if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                            {
                                                MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                                return;

                                            }
                                            /*if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtNetTot.Text), 2))
                                            {
                                                MessageBox.Show("There is a Difference in Credit&Debit and NetTotal", CompanyName);
                                                return;
                                            }*/
                                            //////////TDS VALIDATION
                                            //int TDSFlag = 0;
                                            //TDSFlag = TDSValidation(TxtTDSAccCode.Text);
                                            //if (TDSFlag > 0)
                                            //{
                                            //    DataTable DTMessage = new DataTable();
                                            //    if (TDSFlag == 1)
                                            //    {
                                            //        DTMessage = BL.ShowMessage("CommonAcc", "TDSMismatchAtSave");
                                            //    }
                                            //    else if (TDSFlag == 2)
                                            //    {
                                            //        DTMessage = BL.ShowMessage("CommonAcc1", "TDSinGird");
                                            //    }
                                            //    MessageBox.Show(DTMessage.Rows[0][0].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            //    return;
                                            //}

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
                else
                {
                    StrAction = "Update";
                    if (CmbGRN.Text == "With GRN")
                    {
                        GrdGRN.Tag = "OSSOOOSSNOOOOO";
                    }
                    else if (CmbGRN.Text == "Without GRN")
                    {
                        GrdGRN.Tag = "OOOOOOOOOOOOOO";
                    }
                    if (TxtVoucherDate.Text == "")
                    {
                        MessageBox.Show("Voucher Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    
                    if (TxtVoucherNo.Text != "")
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdGRN))
                            {
                                if (SW.SWGridValidate(GrdBill))
                                {
                                    if (ChkInnerQtyNew() == false)
                                    {
                                        return;
                                    }
                                    /*SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                                    Double TaxAmt, TaxTot;
                                    TaxTot = Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                    TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                                    if (ChkRoundTax.Checked == true)
                                    {
                                        TxtTotTax.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                                    }
                                    else
                                    {
                                        TaxTot = Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                        TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                                        TxtTotTax.Text = TaxTot.ToString();
                                    }
                                    if (ChkTDSRnd.Checked == true)
                                    {
                                        if (CmbPurBillType.Text == "Manufacturing" || CmbPurBillType.Text == "Dealer" || CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Service Provider")
                                        {
                                            //if (ChkTdsWithoutservice.Checked == true)
                                            //{
                                            //    TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                            //}
                                            //else
                                            //{
                                            //    TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                            //}
                                            if (ChkTdsWithoutservice.Checked == true)
                                            {
                                                TxtTdsServiceTax.Text = (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)).ToString();
                                                TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text))) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                                            }
                                            else
                                            {
                                                TxtTdsServiceTax.Text = "0.00";
                                                TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                                            }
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
                                            //if (ChkTdsWithoutservice.Checked == true)
                                            //{
                                            //    TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                            //}
                                            //else
                                            //{
                                            //    TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                            //}
                                            if (ChkTdsWithoutservice.Checked == true)
                                            {
                                                TxtTdsServiceTax.Text = (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)).ToString();
                                                TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text) - (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text))) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                                            }
                                            else
                                            {
                                                TxtTdsServiceTax.Text = "0.00";
                                                TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(txtTdsValue.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 0)).ToString();
                                            }
                                        }
                                        else if (CmbPurBillType.Text == "1st Stage Dealer")
                                        {
                                            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        }
                                        else if (CmbPurBillType.Text == "2nd Stage Dealer")
                                        {
                                            TxtTDSAmt.Text = (SW.STRndFormatNo(((Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100), 2)).ToString();
                                        }
                                    }
                                    if (ChkRndED.Checked == true)
                                    {
                                        TxtEdAmount.Text = SW.STRndFormatNo(Convert.ToDouble(TxtEdAmount.Text), 0).ToString();
                                        TxtCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtCessAmt.Text), 0).ToString();
                                        TxtShCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtShCessAmt.Text), 0).ToString();
                                        TxtSTAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtSTAmt.Text), 0).ToString();
                                        TxtDiscountAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtDiscountAmt.Text), 0).ToString();
                                        TxtPackingForwardingAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtPackingForwardingAmt.Text), 0).ToString();
                                    }*/
                                    if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                    if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                    if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
                                    if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                    {
                                        MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                        return;
                                    }
                                    /*if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtNetTot.Text), 2))
                                    {
                                        MessageBox.Show("There is a Difference in Credit&Debit and NetTotal", CompanyName);
                                        return;
                                    }*/

                                    String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;

                                    int TDSFlag = 0;
                                    TDSFlag = TDSValidation(TxtTDSAccCode.Text);
                                    if (TDSFlag > 0)
                                    {
                                        DataTable DTMessage = new DataTable();
                                        if (TDSFlag == 1)
                                        {
                                            DTMessage = BL.ShowMessage("CommonAcc", "TDSMismatchAtSave");
                                        }
                                        else if (TDSFlag == 2)
                                        {
                                            DTMessage = BL.ShowMessage("CommonAcc1", "TDSinGird");
                                        }
                                        MessageBox.Show(DTMessage.Rows[0][0].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        return;
                                    }
                                    if (MdlAuto.AccountEditable == 0)
                                    {
                                        if (ChkMovedBills(com, "AJ") == false)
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
                                            if (ChkMovedBills(com, "AJ") == false)
                                            {
                                                if (PTotalDebit != Convert.ToDouble(TxtNetTot.Text))
                                                {
                                                    MessageBox.Show("Total Amount " + MdlAuto.Msgdata, SW.strCompanyName);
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
                                    else
                                    {
                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            ChangeRecord(StrAction);
                                        }
                                    }
                                    

                                    //if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                                   /* {
                                      //  if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                                        {
                                        //    if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                            {
                                          //      if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                                {
                                            //        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                                    {
                                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                        {
                                                            ChangeRecord(StrAction);
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }*/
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
        private int TDSValidation(string TDS_AccCode)
        {
            int H = 0;
            double TdsAmount = 0.00;
            DataTable DTTdsLEdger = new DataTable(); DTTdsLEdger = BL.GetTDS_AccountLedgers();
            for (int i = 0; i < GrdAccount.Rows.Count; i++)
            {
                if (Convert.ToString(GrdAccount.Rows[i].Cells[0].Value) == "TO" && Convert.ToString(GrdAccount.Rows[i].Cells[1].Value) == TDS_AccCode)
                {
                    TdsAmount = TdsAmount + Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
                }
                else
                {
                    for (int j = 0; j < DTTdsLEdger.Rows.Count; j++)
                    {
                        if (DTTdsLEdger.Rows[j]["Account"].ToString() == Convert.ToString(GrdAccount.Rows[i].Cells[1].Value))
                        {
                            H = 2;
                            return H;
                        }
                    }
                }
            }
            if (TdsAmount != Convert.ToDouble(TxtTDSAmt.Text))
            {
                H = 1;
            }
            return H;
        }
        private bool ChkMovedBills(string voucherno,string Flag)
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
                SW.SetFunctionalrights("Accounts","Asset Journal");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    DtData4.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Enabled = true;

                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                    CodeGen();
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
                TxtSPartyCode.Clear();
                TxtSVocherNo.Clear();
                txtSlocationName.Clear();
                //TxtFrom.Clear();
                //TxtTo.Clear();
                FillGrid("ShowAll");
                EnterLeave();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                    dt = BL.SelectPurDetailsCapital("", "FillGrid", MdlAuto.StrAccYear, "", "", "","","");
                }
                else if (Load == "process")
                {
                    dt = BL.SelectPurDetailsCapitalProcess(TxtSVocherNo.Text, "BtnProcess", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, txtSLocationCode.Text, TxtSPartyCode.Text, TxtSBillNo.Text);
                }
                else
                {
                    dt = BL.SelectPurDetailsCapital("", "FillGrid1", MdlAuto.StrAccYear, "", "", "", "", "");
                }
               // dt = BL.SelectPurDetailsCapital("", "FillGrid", MdlAuto.StrAccYear, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdPurchaseBill.Rows.Add();
                        GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[3].Value = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", GrdPurchaseBill.Rows[i].Cells[2].Value.ToString());
                        //GrdPurchaseBill.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["BillNo"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[5].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdPurchaseBill.Rows[i].Cells[6].Value = dt.Rows[i]["RoundAmount"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[7].Value = dt.Rows[i]["LocationCode"].ToString();
                    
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                SW.VisibleF1Hlp(TxtSVocherNo, LblHelp, 0);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PurchBill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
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
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void TxtSVocherNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSVocherNo.Text != "")
            //    {
            //        if (TxtTo.Text == "" && TxtFrom.Text == "")
            //        {
            //            dt = BL.SelectPurDetailsCapital(TxtSVocherNo.Text, "SelectHd", "", "", "", "");
            //        }
            //        else if (TxtTo.Text != "" && TxtFrom.Text != "")
            //        {
            //            dt = BL.SelectPurDetailsCapital(TxtSVocherNo.Text, "FromDt2", "", TxtFrom.Text, TxtTo.Text, "");
            //        }
            //        if (dt.Rows.Count > 0)
            //        {
            //            GrdPurchaseBill.Rows.Clear();
            //            for (int i = 0; i < dt.Rows.Count; i++)
            //            {
            //                GrdPurchaseBill.Rows.Add();
            //                GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
            //                GrdPurchaseBill.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
            //                GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["RoundAmount"].ToString();
            //                GrdPurchaseBill.Rows[i].Cells[5].Value = dt.Rows[i]["LocationCode"].ToString();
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

        private void TxtSPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                if (TxtSPartyCode.Text == "Press F1 For Help")
                {
                    TxtSPartyCode.Text = "";
                    TxtSPartyCode.ForeColor = Color.Black;
                }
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
                if (TxtSPartyCode.Text.Length == 0)
                {
                    TxtSPartyCode.Text = "Press F1 For Help";
                    TxtSPartyCode.ForeColor = Color.LightGray;
                }
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                LblPartyHelp.Visible = false;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSPartyCode.Clear();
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
            try
            {
                if (TxtSPartyCode.Text != "")
                {
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        dt = BL.SelectPurDetailsCapital(TxtSPartyCode.Text, "TextChanged1", "", "", "", "","","");
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        dt = BL.SelectPurDetailsCapital(TxtSPartyCode.Text, "TextChanged1", "", TxtFrom.Text, TxtTo.Text, "","","");
                    }
                    if (dt.Rows.Count > 0)
                    {
                        GrdPurchaseBill.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdPurchaseBill.Rows.Add();
                            GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["BillNo"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[5].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdPurchaseBill.Rows[i].Cells[6].Value = dt.Rows[i]["RoundAmount"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[7].Value = dt.Rows[i]["LocationCode"].ToString();
                           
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

        private void TbCtrlPurchaseBill_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlPurchaseBill.SelectedTab.Text == "Edit")
                {
                    FillGrid("");
                    StrAction = "Cancel";
                    Digit();
                    SW.SWCntrlsClear(this);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    SW.SetFunctionalrights("Accounts","Asset Journal");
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
                        Digit();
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
                    if (GrdPurchaseBill.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts","Asset Journal");
                        //FrmPurchesBillEntryCap_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = false;
                        string Vouch = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
                        //string[] Vouchno;
                        //Vouchno = Vouch.Split("/".ToCharArray());
                        TxtLocationCode.Text = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[7].Value);
                        TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        //TxtAccountYear.Text = Vouchno[1];
                        TxtVoucherDate.Text = Convert.ToDateTime(GrdPurchaseBill.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayGRNDetails("SelectGRN", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayAccountDetails("SelectAccount", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayItemDetails("SelectBill", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayCostCentre(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectCostCentre");
                        AccountTotalCal();
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "ASSERT JOURNAL");
                        if (DTValue.Rows.Count > 0)
                        {
                            PTotalDebit = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PTotalDebit = 0;
                        }
                        TbCtrlPurchaseBill.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPurchaseBill.CurrentCell.ColumnIndex == 9)
                    {
                        SW.SetFunctionalrights("Accounts","Asset Journal");
                        //FrmPurchesBillEntryCap_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_SupplierPaymentDt", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "Supplier Payment") == false)
                        {
                            return;
                        }
                        //if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        //{
                        //    if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                        //    {
                        //        if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                        //        {
                        //            if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                        //            {
                        //                if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                        //                {
                        if (ChkMovedBills(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value),"AJ") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectPurDetailsCapital(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", "", "");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "GAJ", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                DtData4.Rows.Clear();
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
            //                    dt = BL.SelectPurDetailsCapital("", "FromDt1", "", TxtFrom.Text, TxtTo.Text, "");
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    dt = BL.SelectPurDetailsCapital(TxtSVocherNo.Text, "", "", TxtFrom.Text, TxtTo.Text, "");
            //                }
            //                GrdPurchaseBill.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdPurchaseBill.Rows.Add();
            //                        GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
            //                        GrdPurchaseBill.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
            //                        GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["RoundAmount"].ToString();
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
            //                    dt = BL.SelectPurDetailsCapital("", "FromDt1", "", TxtFrom.Text, TxtTo.Text, "");
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    dt = BL.SelectPurDetailsCapital(TxtSVocherNo.Text, "", "", TxtFrom.Text, TxtTo.Text, "");
            //                }
            //                GrdPurchaseBill.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdPurchaseBill.Rows.Add();
            //                        GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
            //                        GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
            //                        GrdPurchaseBill.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
            //                        GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["RoundAmount"].ToString();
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                                    if (chkEdEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = txtEdAccCode.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = txtEdAccName.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = TxtEdAmount.Text;

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = txtCessAccCode.Text;
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = txtCessAccName.Text;
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = TxtCessAmt.Text;

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = txtShCessAccCode.Text;
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = txtShCessAccName.Text;
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = TxtShCessAmt.Text;
                                        }
                                    }
                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                        {
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = txtTaxAccCode.Text;
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = txtTaxAccName.Text;
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = TxtSTAmt.Text;

                                        }
                                    }
                                }
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                if (GrdAccount.Rows[e.RowIndex].Cells[1].Value != "")
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = "";
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = "";
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                }
                                if (chkEdEligible.Checked == true)
                                {
                                    GrdAccount.Rows[0].Cells[3].Value = TxtSubTotal.Text;
                                }
                                else
                                {
                                    GrdAccount.Rows[0].Cells[3].Value = txtTotGoodsValue.Text; //TxtGrandTot.Text;
                                }
                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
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

        private void GrdAccount_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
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
                        GrdAccount.CurrentRow.Cells[4].Value = Math.Round(Convert.ToDouble(TxtRndAmt.Text),0);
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
                        GrdAccount.CurrentRow.Cells[4].Value = Math.Round(Convert.ToDouble(TxtRndAmt.Text),0);
                    }
                }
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

        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
            }
            TxtTotalDebit.Text = Math.Round(TotalDebit,0).ToString();
            TxtTotalCredit.Text = Math.Round(TotalCredit,0).ToString();
        }


        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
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
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    if (TxtVoucherDate.Text != "")
                    {
                        strmaxdate = SW.SWGetMaxDate("Tbl_PurchaseBillCapHd", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text);
                        if (strmaxdate != "")
                        {
                            if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                            {
                                TxtVoucherDate.Text = "";
                                MessageBox.Show("Invalid Date");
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

        private void DTP1_Leave(object sender, EventArgs e)
        {
            try
            {
                string strmaxdate = "";
                if (TxtVoucherDate.Text != "")
                {
                    strmaxdate = SW.SWGetMaxDate("Tbl_PurchaseBillCapHd", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text);
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtVoucherDate.Text = "";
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

        private void GrdBill_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbGRN.Text == "Without GRN")
                {
                    if (GrdBill.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                        FrmV.Show(this);
                    }
                }
                if (GrdBill.CurrentCell.ColumnIndex == 9)
                {
                    Callsearch("GSTTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void ChkTdsWithoutservice_CheckedChanged(object sender, EventArgs e)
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

        private void ChkTDSRnd_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
               /* CalculateNetTotal();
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

        private void ChkRoundTax_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                /*CalculateNetTotal();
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

        private void ChkRndED_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void FrmPurchesBillEntryCap_Activated(object sender, EventArgs e)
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

            ValidateDate();
        }

        private void ValidateDate()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    DataTable DtGrn = BL.SelectPurDetails("", "MovedBills", MdlAuto.StrAccYear, "", "", "", TxtPartyCode.Text, TxtBillNo.Text, TxtBillDate.Text, "");
                    if (DtGrn.Rows.Count > 0)
                    {
                        MessageBox.Show("Bill No Already Exist in '" + DtGrn.Rows[0]["VoucherType"].ToString() + "' Entry No : '" + Convert.ToString(DtGrn.Rows[0]["VoucherNo"]) + "'", CompanyName);
                        TxtBillNo.Clear();
                    }
                }
                else
                {
                    DataTable DtGrn = BL.SelectPurDetails("", "MovedBills", MdlAuto.StrAccYear, "", "", "", TxtPartyCode.Text, TxtBillNo.Text, TxtBillDate.Text, "");
                    if (DtGrn.Rows.Count > 0)
                    {
                        if (TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text != Convert.ToString(DtGrn.Rows[0]["VoucherNo"]))
                        {
                            MessageBox.Show("Bill No Already Exist in '" + DtGrn.Rows[0]["VoucherType"].ToString() + "' Entry No : '" + Convert.ToString(DtGrn.Rows[0]["VoucherNo"]) + "'", CompanyName);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblCostHelp.Visible = true;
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
                    LblCostHelp.Visible = false;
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                            CodeGen();
                        }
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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

        private void CostCenter_Click(object sender, EventArgs e)
        {
            try
            {
                //dt = BL.SelectPurDetailsCapital("", "CostCenter", MdlAuto.StrAccYear, "", "");
                PnlCostCenter.Visible = true;
                PnlCostCenter.BringToFront();
                //lblhead1.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                //lblsch1.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value);
                //txtTotalAmount.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[2].Value);
                GrdCostCenter.Rows.Clear();
                //int intCount = Dt.Rows.Count;
                //int intRow;
                //intRow = 0;
                txtTotalAmount.Text = TxtRndAmt.Text;
                dt = BL.SelectPurDetailsCapital("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text,"","");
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
                            if (DtData4.Rows[intCount - 1][1].ToString() == GrdAccount.CurrentRow.Cells[1].Value.ToString())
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
                        if (GrdCostCenter.Rows[i].Cells[0].Value.ToString() != "" && Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value) > 0)
                        {
                            drRow = DtData4.NewRow();
                            drRow["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                            drRow["AccCode"] = GrdAccount.CurrentRow.Cells[1].Value.ToString();
                            drRow["LocationCode"] = GrdCostCenter.Rows[i].Cells[0].Value.ToString();
                            drRow["CostCentreCode"] = GrdCostCenter.Rows[i].Cells[2].Value.ToString();
                            drRow["CostCentreName"] = GrdCostCenter.Rows[i].Cells[3].Value.ToString();
                            drRow["Amount"] = GrdCostCenter.Rows[i].Cells[4].Value.ToString();
                            drRow["RowNo"] = GrdAccount.CurrentRow.Index.ToString();
                            drRow["SlNo"] = i + 1;

                            DtData4.Rows.Add(drRow);

                        }
                    }
                    PnlCostCenter.Visible = false;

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
            PnlCostCenter.Visible = false;
        }

        private void txtEdDesName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtEdDesName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtEdDesName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtSerTaxDes_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ServiceTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtSerTaxDes_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtSerTaxDes_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtTdsTypeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TDSType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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
                    // //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txttaxDescriptionName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SalesTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txttaxDescriptionName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txttaxDescriptionName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void txtServiceTaxPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtServiceTaxPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtServiceTaxPer.Text)))
                    {
                        txtServiceTaxPer.Text = "";
                        txtServiceTaxPer.Focus();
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

        private void txtServiceTaxPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtServiceTaxPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtServiceTaxPer.Text)))
                    {
                        txtServiceTaxPer.Text = "";
                        txtServiceTaxPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtServiceTaxPer.Text), e);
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

        private void txtSerCessPer_Validated(object sender, EventArgs e)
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSerShPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtSerShPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtSerShPer.Text)))
                    {
                        txtSerShPer.Text = "";
                        txtSerShPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtSerShPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTdsValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtTdsValue.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTdsValue_Validated(object sender, EventArgs e)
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

        private void txtTds30kvalue_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                SW.SWNumeric(Convert.ToString(txtTds30kvalue.Text), e);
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
            try
            {
                Double Amt = 0.00, ServiceAmt = 0.00;
                if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
                Amt = Convert.ToDouble(txtTds30kvalue.Text);
                if (txtTotalSerValue.Text == "") txtTotalSerValue.Text = "0.00";
                ServiceAmt = Convert.ToDouble(txtTotalSerValue.Text);
                if (Amt > ServiceAmt)
                {
                    MessageBox.Show("Below 30000 Per Annum should not be greater than Service Value", SW.strCompanyName);
                    txtTds30kvalue.Text = "0.00";
                    return;
                }
                if (Amt > 30000)
                {
                    MessageBox.Show("Below 30000 Per Annum should not be greater than 30000", SW.strCompanyName);
                    txtTds30kvalue.Text = "0.00";
                    return;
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

        private void txtTdsAdvance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtTdsAdvance.Text), e);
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

        private void txtTdsAdvance_Validated(object sender, EventArgs e)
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

        private void txttransporter_Validated(object sender, EventArgs e)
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

        private void txttransporter_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txttransporter.Text), e);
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

        private void txtMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtMaterial.Text), e);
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

        private void txtMaterial_Validated(object sender, EventArgs e)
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

        private void txtOthers_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtOthers.Text), e);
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

        private void txtOthers_Validated(object sender, EventArgs e)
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

        private void txtReceipientPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtReceipientPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtEdTaxPer.Text)))
                    {
                        txtReceipientPer.Text = "";
                        txtReceipientPer.Text = "";
                        txtReceipientPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtEdTaxPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtReceipientPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtReceipientPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtReceipientPer.Text)))
                    {
                        txtReceipientPer.Text = "";
                        txtReceipientPer.Text = "";
                        txtReceipientPer.Focus();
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

        private void txtProviderPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtProviderPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtProviderPer.Text)))
                    {
                        txtProviderPer.Text = "";
                        txtProviderPer.Text = "";
                        txtProviderPer.Focus();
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

        private void txtProviderPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtProviderPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtProviderPer.Text)))
                    {
                        txtProviderPer.Text = "";
                        txtProviderPer.Text = "";
                        txtProviderPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtProviderPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTaxablePer_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (txtTaxablePer.Text != "")
                //{
                //    if (SW.SWChkPercentage(Convert.ToDouble(txtTaxablePer.Text)))
                //    {
                //        txtTaxablePer.Text = "";
                //        txtTaxablePer.Text = "";
                //        txtTaxablePer.Focus();
                //    }
                //}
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

        private void txtTaxablePer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (txtTaxablePer.Text != "")
                //{
                //    if (SW.SWChkPercentage(Convert.ToDouble(txtTaxablePer.Text)))
                //    {
                //        txtTaxablePer.Text = "";
                //        txtTaxablePer.Text = "";
                //        txtTaxablePer.Focus();
                //    }
                //}
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtTaxablePer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboServiceType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                dt = BL.SelectPurDetailsCapital(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "","","");
                if (TxtSubTotal.Text != "")
                {
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                        {
                            txtTaxablePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                            txtTaxableValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                        }
                        else
                        {
                            txtTaxablePer.Text = "0.00";
                            txtTaxableValue.Text = (Convert.ToDouble(txtTotalSerValue.Text)).ToString();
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
                            txtReceipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                            txtReceipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                        }
                        else
                        {
                            txtReceipientPer.Text = "0.00";
                            txtReceipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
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

        private void CboSerTaxApplicable_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CboServiceType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbSTType_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void cmbtds_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdAccount_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex != -1)
                {
                    if (GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value != null && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString() != "")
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
                                Digit();
                                string asad = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                                string coval = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                                if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                            
                                    if (e.RowIndex >= 1)
                                    {
                                        #region OldCode
                                        /*
                                    if (chkEdEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = txtEdAccCode.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = txtEdAccName.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = Convert.ToDouble(TxtEdAmount.Text) / 2;
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = "A00248";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = "CENVAT CREDIT - RESERVE A/C";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = Convert.ToDouble(TxtEdAmount.Text) / 2;
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                            if (Convert.ToDouble(TxtCessPer.Text) > 0 && Convert.ToDouble(TxtCessAmt.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = txtCessAccCode.Text;
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = txtCessAccName.Text;
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = Convert.ToDouble(TxtCessAmt.Text) / 2;
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";

                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = "A00249";
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = "CENVAT CREDIT EDU. CESS @2% - RESERVE A/C";
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = Convert.ToDouble(TxtCessAmt.Text) / 2;
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";
                                            }

                                            if (Convert.ToDouble(TxtShCessPer.Text) > 0 && Convert.ToDouble(TxtShCessAmt.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + 4].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 4].Cells[1].Value = txtShCessAccCode.Text;
                                                GrdAccount.Rows[e.RowIndex + 4].Cells[2].Value = txtShCessAccName.Text;
                                                GrdAccount.Rows[e.RowIndex + 4].Cells[3].Value = Convert.ToDouble(TxtShCessAmt.Text) / 2;
                                                GrdAccount.Rows[e.RowIndex + 4].Cells[4].Value = "0.00";

                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + 5].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 5].Cells[1].Value = "A00250";
                                                GrdAccount.Rows[e.RowIndex + 5].Cells[2].Value = "CENVAT CREDIT H.EDU. CESS @1% - RESERVE A/C";
                                                GrdAccount.Rows[e.RowIndex + 5].Cells[3].Value = Convert.ToDouble(TxtShCessAmt.Text) / 2;
                                                GrdAccount.Rows[e.RowIndex + 5].Cells[4].Value = "0.00";
                                            }
                                        }
                                    }
                                    if (ChkSerTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtServiceTaxPer.Text) > 0 && Convert.ToDouble(txtServiceTaxValue.Text) > 0)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = txtSerTaxPerAcc.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = txtSerTaxAccName.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = txtServiceTaxValue.Text;
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            if (Convert.ToDouble(txtSerCessPer.Text) > 0 && Convert.ToDouble(txtSerCessValue.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = txtSerCessPerAcc.Text;
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = txtSerCessAccName.Text;
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = txtSerCessValue.Text;
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                            }

                                            if (Convert.ToDouble(txtSerShPer.Text) > 0 && Convert.ToDouble(txtSerShValue.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = txtSerShCessPerAcc.Text;
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = txtSerShCessAccName.Text;
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = txtSerShValue.Text;
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                            }
                                        }
                                    }
                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                        {
                                            if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                            {

                                                int Row1 = 0, Row2 = 0;
                                                if (chkEdEligible.Checked == true)
                                                {
                                                    Row1 = 6; Row2 = 7;
                                                }
                                                else
                                                {
                                                    Row1 = 0; Row2 = 1;
                                                }
                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[e.RowIndex + Row1].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + Row1].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[e.RowIndex + Row1].Cells[2].Value = txtTaxAccName.Text;
                                                if (CmbSTType.Text == "VAT")
                                                {
                                                    GrdAccount.Rows[e.RowIndex + Row1].Cells[3].Value = Convert.ToDouble(TxtSTAmt.Text) / 2;
                                                }
                                                else
                                                {
                                                    GrdAccount.Rows[e.RowIndex + Row1].Cells[3].Value = TxtSTAmt.Text;
                                                }

                                                GrdAccount.Rows[e.RowIndex + Row1].Cells[4].Value = "0.00";
                                                if (CmbSTType.Text == "VAT")
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[e.RowIndex + Row2].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[e.RowIndex + Row2].Cells[1].Value = "A00177";
                                                    GrdAccount.Rows[e.RowIndex + Row2].Cells[2].Value = "VAT - TN @5% RESERVE";
                                                    if (CmbSTType.Text == "VAT")
                                                    {
                                                        GrdAccount.Rows[e.RowIndex + Row2].Cells[3].Value = Convert.ToDouble(TxtSTAmt.Text) / 2;
                                                    }
                                                    else
                                                    {
                                                        GrdAccount.Rows[e.RowIndex + Row2].Cells[3].Value = TxtSTAmt.Text;
                                                    }
                                                    GrdAccount.Rows[e.RowIndex + Row2].Cells[4].Value = "0.00";
                                                }
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[e.RowIndex].Cells[2].Value = txtTaxAccName.Text;
                                                if (CmbSTType.Text == "VAT")
                                                {
                                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = Convert.ToDouble(TxtSTAmt.Text) / 2;
                                                }
                                                else
                                                {
                                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = TxtSTAmt.Text;
                                                }

                                                GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                                if (CmbSTType.Text == "VAT")
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = "A00177";
                                                    GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = "VAT - TN @5% RESERVE";
                                                    if (CmbSTType.Text == "VAT")
                                                    {
                                                        GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = Convert.ToDouble(TxtSTAmt.Text) / 2;
                                                    }
                                                    else
                                                    {
                                                        GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = TxtSTAmt.Text;
                                                    }
                                                    GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                                }
                                            }
                                        }
                                    }
                                    */
                                        #endregion

                                        #region NewCode
                                        int intRowNo = e.RowIndex;
                                        /*if (chkEdEligible.Checked == true)
                                        {
                                            if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                            {

                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();

                                                }

                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtEdAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtEdAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtEdAmount.Text) / 2,0);
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                intRowNo = intRowNo + 1;

                                                GrdAccount.Rows.Add();
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = "A00248";
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = "CENVAT CREDIT - RESERVE A/C";
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtEdAmount.Text) / 2,0);
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                intRowNo = intRowNo + 1;

                                                if (Convert.ToDouble(TxtCessPer.Text) > 0 && Convert.ToDouble(TxtCessAmt.Text) > 0)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCessAccCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtCessAccName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtCessAmt.Text) / 2,0);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                    intRowNo = intRowNo + 1;

                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00249";
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = "CENVAT CREDIT EDU. CESS @2% - RESERVE A/C";
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtCessAmt.Text) / 2,0);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                    intRowNo = intRowNo + 1;
                                                }

                                                if (Convert.ToDouble(TxtShCessPer.Text) > 0 && Convert.ToDouble(TxtShCessAmt.Text) > 0)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtShCessAccCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtShCessAccName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtShCessAmt.Text) / 2,0);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                    intRowNo = intRowNo + 1;

                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00250";
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = "CENVAT CREDIT H.EDU. CESS @1% - RESERVE A/C";
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtShCessAmt.Text) / 2,0);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                    intRowNo = intRowNo + 1;

                                                }
                                            }
                                        }
                                        if (ChkSerTaxEligible.Checked == true)
                                        {
                                            if (Convert.ToDouble(txtServiceTaxPer.Text) > 0 && Convert.ToDouble(txtServiceTaxValue.Text) > 0)
                                            {

                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                }
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtSerTaxPerAcc.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtSerTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(txtServiceTaxValue.Text),0);
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                intRowNo = intRowNo + 1;
                                                if (Convert.ToDouble(txtSerCessPer.Text) > 0 && Convert.ToDouble(txtSerCessValue.Text) > 0)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtSerCessPerAcc.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtSerCessAccName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(txtSerCessValue.Text),0);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                    intRowNo = intRowNo + 1;
                                                }

                                                if (Convert.ToDouble(txtSerShPer.Text) > 0 && Convert.ToDouble(txtSerShValue.Text) > 0)
                                                {

                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtSerShCessPerAcc.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtSerShCessAccName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(txtSerShValue.Text),0);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                    intRowNo = intRowNo + 1;
                                                }
                                            }
                                        }
                                        if (chkSaleTaxEligible.Checked == true)
                                        {
                                            if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                            {
                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();

                                                }
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                if (CmbSTType.Text == "VAT")
                                                {
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtSTAmt.Text) / 2,0);
                                                }
                                                else
                                                {
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtSTAmt.Text),0);
                                                }

                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                                intRowNo = intRowNo + 1;
                                                if (CmbSTType.Text == "VAT")
                                                {
                                                    GrdAccount.Rows.Add();
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00177";
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = "VAT - TN @5% RESERVE";
                                                    if (CmbSTType.Text == "VAT")
                                                    {
                                                        GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtSTAmt.Text) / 2,0);
                                                    }
                                                    else
                                                    {
                                                        GrdAccount.Rows[intRowNo].Cells[3].Value = Math.Round(Convert.ToDouble(TxtSTAmt.Text),0);
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                }

                                            }
                                        }
                                        */
                                        #endregion
                                        

                                        int intCount = 0;

                                        var Results = from row in DtAccountDet.AsEnumerable()
                                                      select row;

                                        DataTable Found = new DataTable();
                                        if (Results.Any())
                                        {
                                            Found = Results.CopyToDataTable();
                                        }
                                        intCount = intRowNo;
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
                                                if (intCount != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();

                                                }
                                                GrdAccount.Rows[intCount].Cells[0].Value = "BY";
                                                GrdAccount.Rows[intCount].Cells[1].Value = Account.AccCode;
                                                GrdAccount.Rows[intCount].Cells[2].Value = Account.AccName;
                                                GrdAccount.Rows[intCount].Cells[4].Value = "0";
                                                GrdAccount.Rows[intCount].Cells[3].Value = Math.Round(Account.Value, 2);

                                                intCount = intCount + 1;
                                            }
                                        }
                                    }
                                }
                                else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = TxtPartyCode.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = TxtPartyName.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = Math.Round(Convert.ToDouble(TxtRndAmt.Text),0);

                                    if (Convert.ToDouble(TxtTDSAmt.Text) > 0)
                                    {
                                        GrdAccount.Rows.Add();
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = TxtPartyCode.Text;
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = TxtPartyName.Text;
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = Math.Round(Convert.ToDouble(TxtTDSAmt.Text),0);
                                        GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";

                                        GrdAccount.Rows.Add();
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "TO";
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = TxtTDSAccCode.Text;
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = TxtTDSAccName.Text;
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = "0.00";
                                        GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = Math.Round(Convert.ToDouble(TxtTDSAmt.Text),0);
                                    }

                                    //added in new For Eligible ///
                                    double dblgrandtotal = 0;
                                    if (Convert.ToDouble(TxtFreight.Text) > 0)
                                    {
                                        dblgrandtotal = Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text);
                                    }
                                    else
                                    {

                                        dblgrandtotal = Convert.ToDouble(TxtGrandTot.Text) - Convert.ToDouble(TxtDiscountAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtFreight.Text);
                                    }
                                    if (chkEdEligible.Checked == false)
                                    {
                                        dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                                    }
                                    if (ChkSerTaxEligible.Checked == false)
                                    {
                                        dblgrandtotal = dblgrandtotal + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text);
                                    }
                                    if (chkSaleTaxEligible.Checked == false)
                                    {
                                        dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtSTAmt.Text);
                                    }

                                   // GrdAccount.Rows[0].Cells[3].Value = Math.Round(dblgrandtotal,0).ToString();
                                    //end///
                                }
                                else
                                {
                                    MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                                }
                            }
                        }
                    }
                }
                int count = 0;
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

        private void TxtTdsServiceTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtTdsServiceTax.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void linkbtnServiceTax_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                CboServiceType.SelectedIndex = -1;
                CboSerTaxApplicable.SelectedIndex = -1;
                txtTaxablePer.Text = "0.00";
                txtTaxableValue.Text = "0.00";
                txtProviderPer.Text = "0.00";
                txtProviderValue.Text = "0.00";
                txtReceipientPer.Text = "0.00";
                txtReceipientValue.Text = "0.00";
                txtSerTaxDesName.Clear();
                txtSerTaxDesCode.Clear();
                txtServiceTaxPer.Text = "0.00";
                txtServiceTaxValue.Text = "0.00";
                txtSerCessPer.Text = "0.00";
                txtSerCessValue.Text = "0.00";
                txtSerShPer.Text = "0.00";
                txtSerShValue.Text = "0.00";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void linkbtnED_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                txtEdDesName.Clear();
                txtEDDesCode.Clear();
                txtEdTaxPer.Text = "0.00";
                TxtEdAmount.Text = "0.00";
                TxtCessPer.Text = "0.00";
                TxtCessAmt.Text = "0.00";
                TxtShCessPer.Text = "0.00";
                TxtShCessAmt.Text = "0.00";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void linkbtnSalesTax_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                CmbSTType.SelectedIndex = -1;
                txttaxDescriptionName.Clear();
                txtTaxDesCode.Clear();
                TxtSTPer.Text = "0.00";
                TxtSTAmt.Text = "0.00";
                CmbBillType.SelectedIndex = -1;
                TxtFormRecvDt.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void linkbtnTDS_Click(object sender, EventArgs e)
        {
            cmbtds.SelectedIndex = -1;
            txtTdsTypeCode.Clear();
            txtTdsTypeName.Clear();
            txtTdsValue.Text = "0.00";
            TxtTDSPer.Text = "0.00";
            TxtTDSAmt.Text = "0.00";
            TxtTDSAccCode.Clear();
            TxtTDSAccName.Clear();
            txtTds30kvalue.Text = "0.00";
            txtTdsAdvance.Text = "0.00";
            txttransporter.Text = "0.00";
            txtMaterial.Text = "0.00";
            txtOthers.Text = "0.00";
            TxtTdsServiceTax.Text = "0.00";
        }

        private void txtSerShPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtSerShPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(txtSerShPer.Text)))
                    {
                        txtSerShPer.Text = "";
                        txtSerShPer.Focus();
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

        private void TxtTdsServiceTax_Validated(object sender, EventArgs e)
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

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "" && GrdAccount.CurrentCell.ColumnIndex == 5)
                {
                    DataTable dts = new DataTable();
                    dts = BL.SelectPurDetailsCapital(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "","","");
                    if (dts.Rows.Count > 0)
                    {
                        PnlCostCenter.Visible = true;
                        PnlCostCenter.BringToFront();
                        GrdCostCenter.Rows.Clear();
                        txtTotalAmount.Text = GrdAccount.CurrentRow.Cells[3].Value.ToString();
                        GrdCostCenter.Rows.Clear();
                        int intCount = DtData4.Rows.Count;
                        int intRow = 0;
                        if (DtData4.Rows.Count > 0)
                        {
                            for (int i = 0; i <= intCount - 1; i++)
                            {
                                if (DtData4.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[1].Value.ToString())
                                {
                                    GrdCostCenter.Rows.Add();
                                    GrdCostCenter.Rows[intRow].Cells[0].Value = DtData4.Rows[i]["LocationCode"].ToString();
                                    GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtData4.Rows[i]["LocationCode"].ToString());
                                    GrdCostCenter.Rows[intRow].Cells[2].Value = DtData4.Rows[i]["CostCentreCode"].ToString();
                                    GrdCostCenter.Rows[intRow].Cells[3].Value = DtData4.Rows[i]["CostCentreName"].ToString();
                                    GrdCostCenter.Rows[intRow].Cells[4].Value = DtData4.Rows[i]["Amount"].ToString();

                                    intRow++;
                                }
                            }

                            {
                                dt = BL.SelectCostCenterPending(TxtVoucherNo.Text, "CostCenter", MdlAuto.StrAccYear, GrdAccount.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text, DtData4);
                                //GrdCostCenter.Rows.Clear();
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[intRow].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[4].Value = "0.00";
                                        intRow++;
                                    }
                                }
                            }
                        }
                        else
                        {
                            //if (StrAction == "Save")
                            //{
                            dt = BL.SelectPurDetailsCapital("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text,"","");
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
               // string VocherNo = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
                //String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
                dt4 = BL.SelectPurDetailsCapital(VocheNo, "SelectCostCenter", "", "", "", "", "", "");
                //if (dt4.Rows.Count > 0)
                //{
                //    GrdCostCenter.Rows.Clear();
                //    for (int i = 0; i < dt4.Rows.Count; i++)
                //    {
                //        GrdCostCenter.Rows.Add();
                //        GrdCostCenter.Rows[i].Cells[0].Value = dt4.Rows[i]["LocationCode"].ToString();
                //        GrdCostCenter.Rows[i].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdCostCenter.Rows[i].Cells[0].Value.ToString());
                //        GrdCostCenter.Rows[i].Cells[2].Value = dt4.Rows[i]["CostCentreCode"].ToString();
                //        GrdCostCenter.Rows[i].Cells[3].Value = dt4.Rows[i]["CostCentreName"].ToString();
                //        GrdCostCenter.Rows[i].Cells[4].Value = dt4.Rows[i]["Amount"].ToString();
                //    }
                //}
                DtData4 = dt4;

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
                String VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String AccCode = Convert.ToString(GrdAccount.Rows[GrdAccount.CurrentRow.Index].Cells[1].Value);

                        if ((DtData4.Rows[j - 1][0].ToString() == VoucherNo & DtData4.Rows[j - 1][1].ToString() == AccCode))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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
        private void FillInnerGridCostCentre(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData4")
                    {
                        GrdCostCenter.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtData4.Rows[inti]["AccCode"].ToString() == Convert.ToString(GrdAccount.Rows[GrdAccount.CurrentRow.Index].Cells[1].Value)))
                            {
                                GrdCostCenter.Rows.Add();
                                GrdCostCenter.Rows[intr].Cells[0].Value = TxtLocationCode.Text;
                                GrdCostCenter.Rows[intr].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdCostCenter.Rows[intr].Cells[0].Value.ToString());
                                GrdCostCenter.Rows[intr].Cells[2].Value = DtData4.Rows[inti]["CostCentreCode"].ToString();
                                GrdCostCenter.Rows[intr].Cells[3].Value = DtData4.Rows[inti]["CostCentreName"].ToString();
                                GrdCostCenter.Rows[intr].Cells[4].Value = DtData4.Rows[inti]["Amount"].ToString();
                                intr += 1;
                            }
                            //else
                            //{
                            //    dt = BL.SelectPurDetailsCapital("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
                            //    if (dt.Rows.Count > 0)
                            //    {
                            //        for (int i = 0; i < dt.Rows.Count; i++)
                            //        {
                            //            //if ((Dt.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (Dt.Rows[i][0].ToString() == TxtGroupHeadName.Text))
                            //            //{
                            //            GrdCostCenter.Rows.Add();
                            //            GrdCostCenter.Rows[i].Cells[0].Value = TxtLocationCode.Text;
                            //            GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                            //            GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                            //            GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                            //            GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                            //        }
                            //    }
                            //}
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st1 = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st1.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCenter_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkServiceValue_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void GrdCostCenter_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCenter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdAccount.CurrentCell.ColumnIndex == 1)
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                FrmV.Show(this);
            }
            else
            {
                // e.SuppressKeyPress = false;
            }
        }

        private void chkEdEligible_CheckedChanged(object sender, EventArgs e)
        {
            if (chkEdEligible.Checked == false)
            {
                GrdAccount.Rows.Clear();
                double pfamttotal = 0;
                double dblFreightTotal = 0;
                double dblOtherCharges = 0;
                int intCount = 0;
                for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    if (GrdBill.Rows[i].Cells[0].Value != null)
                    {
                        intCount = intCount + 1;
                    }
                }
                if (TxtPackingForwardingAmt.Text == "") TxtPackingForwardingAmt.Text = "0.00";
                if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
                if (TxtOtherCharge.Text == "") TxtOtherCharge.Text = "0.00";
                if (Convert.ToDouble(TxtPackingForwardingAmt.Text) > 0)
                {
                    pfamttotal = Convert.ToDouble(TxtPackingForwardingAmt.Text) / intCount;
                }
                if (Convert.ToDouble(TxtFreight.Text) > 0)
                {
                    dblFreightTotal = Convert.ToDouble(TxtFreight.Text) / intCount;
                }
                if (Convert.ToDouble(TxtOtherCharge.Text) > 0)
                {
                    dblOtherCharges = Convert.ToDouble(TxtOtherCharge.Text) / intCount;
                }
               /* for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    GrdAccount.Rows.Add();
                    GrdAccount.Rows[i].Cells[0].Value = "BY";
                    GrdAccount.Rows[i].Cells[1].Value = GrdBill.Rows[i].Cells[0].Value;
                    GrdAccount.Rows[i].Cells[2].Value = GrdBill.Rows[i].Cells[1].Value;
                    if ((chkSaleTaxEligible.Checked == false) && (chkEdEligible.Checked == false))
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                    else if ((chkSaleTaxEligible.Checked == false) && (chkEdEligible.Checked == true))
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                }*/

            }

        }

        private void txtEdDesName_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdBill_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void chkSaleTaxEligible_CheckedChanged(object sender, EventArgs e)
        {
            if (chkSaleTaxEligible.Checked == false)
            {
                GrdAccount.Rows.Clear();
                double pfamttotal = 0;
                double dblFreightTotal = 0;
                double dblOtherCharges = 0;
                int intCount = 0;
                for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    if (GrdBill.Rows[i].Cells[0].Value != null)
                    {
                        intCount = intCount + 1;
                    }
                }
                if (TxtPackingForwardingAmt.Text == "") TxtPackingForwardingAmt.Text = "0.00";
                if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
                if (TxtOtherCharge.Text == "") TxtOtherCharge.Text = "0.00";
                if (Convert.ToDouble(TxtPackingForwardingAmt.Text) > 0)
                {
                    pfamttotal = Convert.ToDouble(TxtPackingForwardingAmt.Text) / intCount;
                }
                if (Convert.ToDouble(TxtFreight.Text) > 0)
                {
                    dblFreightTotal = Convert.ToDouble(TxtFreight.Text) / intCount;
                }
                if (Convert.ToDouble(TxtOtherCharge.Text) > 0)
                {
                    dblOtherCharges = Convert.ToDouble(TxtOtherCharge.Text) / intCount;
                }
               /* for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    GrdAccount.Rows.Add();
                    GrdAccount.Rows[i].Cells[0].Value = "BY";
                    GrdAccount.Rows[i].Cells[1].Value = GrdBill.Rows[i].Cells[0].Value;
                    GrdAccount.Rows[i].Cells[2].Value = GrdBill.Rows[i].Cells[1].Value;
                    if ((chkSaleTaxEligible.Checked == false) && (chkEdEligible.Checked == false))
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                    else if ((chkSaleTaxEligible.Checked == false) && (chkEdEligible.Checked == true))
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + dblFreightTotal + dblOtherCharges + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                }*/


            }
        }

        private void ChkSerTaxEligible_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSerTaxEligible.Checked == false)
            {
                GrdAccount.Rows.Clear();
                double pfamttotal = 0;
                int intCount = 0;
                for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    if (GrdBill.Rows[i].Cells[0].Value != null)
                    {
                        intCount = intCount + 1;
                    }
                }
                if (Convert.ToDouble(TxtPackingForwardingAmt.Text) > 0)
                {
                    pfamttotal = Convert.ToDouble(TxtPackingForwardingAmt.Text) / intCount;
                }
               /* for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
                {
                    GrdAccount.Rows.Add();
                    GrdAccount.Rows[i].Cells[0].Value = "BY";
                    GrdAccount.Rows[i].Cells[1].Value = GrdBill.Rows[i].Cells[0].Value;
                    GrdAccount.Rows[i].Cells[2].Value = GrdBill.Rows[i].Cells[1].Value;
                    if (chkSaleTaxEligible.Checked == false)
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[3].Value = (Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value) + pfamttotal + Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value));
                    }
                }*/


            }
        }

        private void TxtBillAmt_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtBillDiffAmt_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbSTType_Validated(object sender, EventArgs e)
        {
            if (CmbSTType.Text == "CST")
            {
                CmbBillType.Text = "FORM C";
            }
            else
            {
                CmbBillType.Text = "";
            }
        }

        private void TxtFreight_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtTDSPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblTo_Click(object sender, EventArgs e)
        {

        }

        private void txtAdditionalAmount_Validated(object sender, EventArgs e)
        {
            if (txtAdditionalAmount.Text != "")
            {

                CalculateNetTotal();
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

                txtSlocationName.Clear();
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
        private void TxtSPartyName_Leave(object sender, EventArgs e)
        {
           
        }
        private void TxtSBillNo_Leave(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text.Length == 0)
            {
                TxtSBillNo.Text = "Press F1 For Help";
                TxtSBillNo.ForeColor = Color.LightGray;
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

            TxtSPartyCode.ForeColor = Color.Gray;
            TxtSPartyCode.Text = "Press F1 For Help";
            this.TxtSPartyCode.Leave += new System.EventHandler(this.TxtSPartyName_Leave);
            this.TxtSPartyCode.Enter += new System.EventHandler(this.TxtSPartyCode_Enter);

            TxtSBillNo.ForeColor = Color.Gray;
            TxtSBillNo.Text = "Press F1 For Help";
            this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
            this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);


        }

        private void BtnProcess1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("process");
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

            if (TxtSPartyCode.Text == "Press F1 For Help")
            {
                TxtSPartyCode.Text = "";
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


            if (TxtSPartyCode.Text == "")
            {
                TxtSPartyCode.ForeColor = Color.Gray;
                TxtSPartyCode.Text = "Press F1 For Help";
                this.TxtSPartyCode.Leave += new System.EventHandler(this.TxtSPartyCode_Leave);
                this.TxtSPartyCode.Enter += new System.EventHandler(this.TxtSPartyCode_Enter);
            }


        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSLocationCode_Enter_1(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text == "Press F1 For Help")
            {
                txtSLocationCode.Text = "";
                txtSLocationCode.ForeColor = Color.Black;
            }
        }

        private void txtSLocationCode_Leave_1(object sender, EventArgs e)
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        txtSLocationCode.Clear();
                        txtSlocationName.Clear();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtSLocationCode.Clear();
                    txtSlocationName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SBillNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
            FrmV.Show(this);
        }

        private void TxtSBillNo_Enter_1(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
                TxtSBillNo.ForeColor = Color.Black;
            }
        }

        private void TxtSBillNo_Leave_1(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text.Length == 0)
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtSBillNo.Text = "Press F1 For Help";
                TxtSBillNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void TxtSBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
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

        private void GrdGRN_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 0)
            {
                if (GrdGRN.CurrentRow.Cells[0].Value != null)
                {
                    if (GrdGRN.CurrentRow.Cells[0].Value.ToString() == "True")
                    {
                        string strGrnNo = GrdGRN.CurrentRow.Cells[1].Value.ToString();

                        for (int i = 0; i <= GrdGRN.Rows.Count - 1; i++)
                        {
                            if (GrdGRN.Rows[i].Cells[1].Value != null)
                            {
                                if (strGrnNo == GrdGRN.Rows[i].Cells[1].Value.ToString())
                                {
                                    GrdGRN.Rows[i].Cells[0].Value = true;
                                }
                            }
                        }
                    }
                }
            }
        }

        private void txtInputineligible_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtInputineligible.Text), e);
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

        private void ChkRndServiceTax_CheckedChanged(object sender, EventArgs e)
        {
            double amt = 0.0;
            if (ChkRndServiceTax.Checked == true)
            {
                amt = Convert.ToDouble(txtServiceTaxValue.Text);
                txtServiceTaxValue.Text = Math.Round(amt, 0).ToString();
                amt = 0; amt = Convert.ToDouble(txtSerCessValue.Text);
                txtSerCessValue.Text = Math.Round(amt, 0).ToString();
                amt = Convert.ToDouble(txtSerShValue.Text);
                txtSerShValue.Text = Math.Round(amt, 0).ToString();

            }
            else
            {
                amt = Convert.ToDouble(txtServiceTaxValue.Text);
                txtServiceTaxValue.Text = Math.Round(amt, 2).ToString();
                amt = 0; amt = Convert.ToDouble(txtSerCessValue.Text);
                txtSerCessValue.Text = Math.Round(amt, 2).ToString();
                amt = Convert.ToDouble(txtSerShValue.Text);
                txtSerShValue.Text = Math.Round(amt, 2).ToString();
            }
            CalculateNetTotal();
        }

        private void txtSerTaxDesName_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtSerTaxDesCode_TextChanged(object sender, EventArgs e)
        {

        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts","Asset Journal");
            SW.SWCntrlsClear(this);
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            string Vouch = Convert.ToString(VoucherNo);
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_PurchaseBillCapHd", "VoucherNo", VoucherNo);
            TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            TxtVoucherDate.Text = Convert.ToDateTime(SW.SWGet_Name("VoucherDate", "Tbl_PurchaseBillCapHd", "VoucherNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable("SelectHd", VoucherNo);
            DisplayGRNDetails("SelectGRN", VoucherNo);
            DisplayAccountDetails("SelectAccount", VoucherNo);
            DisplayItemDetails("SelectBill", VoucherNo);
            DisplayHeaderTable("SelectHd", VoucherNo);
            DisplayCostCentre(VoucherNo, "SelectCostCentre");
            AccountTotalCal();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void TxtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "PurchaseCapBillLastVoucher", "");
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
                        Dt = BL.SelectNarration("", "PurchaseCapBillLastLedger", Acccode);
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

        private void TxtNarration_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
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

        private void txtAdditionalAmount_Leave(object sender, EventArgs e)
        {
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (txtAdditionalAmount.Text == "") txtAdditionalAmount.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)).ToString();
            
        }

        private void TxtInputInEligPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtInputInEligPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtInputInEligPer.Text)))
                    {
                        TxtInputInEligPer.Text = "";
                        TxtInputInEligPer.Text = "";
                        TxtInputInEligPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtInputInEligPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInputInEligPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInputInEligPer.Text != "")
                {
                    if (SW.SWChkPercentage(Convert.ToDouble(TxtInputInEligPer.Text)))
                    {
                        TxtInputInEligPer.Text = "";
                        TxtInputInEligPer.Text = "";
                        TxtInputInEligPer.Focus();
                    }
                }
                CalculateNetTotal();
                //GridCalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            LblBillHelp.Visible = false;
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
            GridCalculate();
            //SubTotal();
        }

        private void GrdBill_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            /*if (TxtInputInEligPer.Text != "")
            {
                GridCalculate();
                SubTotal();
            }*/
        }

        private void TxtFreight_Leave(object sender, EventArgs e)
        {
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (txtAdditionalAmount.Text == "") txtAdditionalAmount.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";

            txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtAdditionalAmount.Text)).ToString();
            
        }

        private void TxtBillDate_Validated(object sender, EventArgs e)
        {
            ValidateDate();
        }

        private void txtTotalSerValue_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void linkbtnTDS_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            cmbtds.Text = "";
            txtTdsTypeCode.Text = "";
            txtTdsTypeName.Text = "";
            txtTdsValue.Text = "0.00";
            TxtTDSPer.Text = "0.00";
            TxtTDSAmt.Text = "0.00";
            TxtTDSAccCode.Text = "";
            TxtTDSAccName.Text = "";
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtBillDate.Text != "")
            {
                ValidateDate();
            }
        }
        private bool ChkInnerQtyNew()
        {
            bool ChkQty = true;
            string AccCode, Status;
            Double Schqty = 0, SchDtQty = 0;
            for (int i = 0; i < GrdAccount.Rows.Count - 1; i++)
            {

                if (Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value) > 0)
                {

                    AccCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    Schqty = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    Status = Convert.ToString(SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));



                    Status = "";
                    Status = Convert.ToString(SW.SWGet_NameTwo("CostCentreApplicable", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                    if (Status == "YES")
                    {
                        string VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                        int inti = 0;
                        int intj = 0;
                        intj = DtData4.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["VoucherNo"].ToString() == VoucherNo) & (DtData4.Rows[inti]["AccCode"].ToString() == AccCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DtData4.Rows[inti]["Amount"].ToString());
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
        }

        private void GrdBill_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (GrdBill.CurrentCell.ColumnIndex == 9)
                {
                    Callsearch("GSTTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillCapitalGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            e.Handled = true;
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

    }
}
