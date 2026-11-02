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
    public partial class FrmNonAccountsPurchesBillEntryGST : Form
    {
        SWOTCommon SW = new SWOTCommon();
        //SWOTCommonNew SW1 = new SWOTCommonNew();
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
        DataTable DtAccountDetGST = new DataTable();
        Double PDebitTotal = 0;
        String Data = "0";
        int app = 0;
        DataTable dtcal;
        String LState = "", VState = "";
        String StrAction, StrErrorResult;
        int _intIncNo;
        string allow = "";
        string TotalVal = "";
        string FlagG = "PV";
        String Dta = "0";
        Double AService = 0.00;
        Double AService1 =0.00;
        Double AService2 =0.00;
        Double AService3 = 0.00;

        public FrmNonAccountsPurchesBillEntryGST()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            EnterLeave();
        }

        //private const int WM_NCLBUTTONDBLCLK = 0xA3;
        //const int WM_SYSCOMMAND = 0x0112;
        //const int SC_MOVE = 0xF010;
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

        public FrmNonAccountsPurchesBillEntryGST(string VoucherNo1 = "")
         {
            InitializeComponent();
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
         
            DtAccountDet.Columns.Add(new DataColumn("ProductCode",typeof(string)));
            DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
            DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
            DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
            DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));
            //DTP1.Enabled = false;
            CmbStatus.Text = "Pending";
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(VoucherNo1))
            {
                label49.Visible = true;
                CmbStatus.Visible = true;
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                string sp = (Convert.ToString(VoucherNo1));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtVoucherNo.Text = Convert.ToString(VoucherNo1).Substring(sps[0].Length - 7, 7);
                DisplayHeaderTable("SelectHd", VoucherNo1);
                DisplayGRNDetails("SelectGRN", VoucherNo1);
                DisplayAccountDetails("SelectAccount", VoucherNo1);
                DisplayItemDetails("SelectBill", VoucherNo1);
                DisplayCostCentre(VoucherNo1, "SelectCostCentre");
                DisplayService(VoucherNo1, "SelectService");
                GrdGRN.ReadOnly = true;
                GrdBill.ReadOnly = true;
                GrdService.ReadOnly = true;
                GrdAccount.ReadOnly = true;
                GrdBill.Columns[0].ReadOnly = true;
                GrdBill.Columns[17].ReadOnly = true;
                //CmbGRN.DropDownStyle = ComboBoxStyle.DropDownList;
                CmbGRN.Enabled = false;
                GrdService.Enabled = false;
                GrdTaxDetails.Enabled = false;
                //GrdGRN.Enabled = false;
                //GrdBill.Enabled = false;
                //GrdAccount.Enabled = false;
                txtTdsTypeCode.Enabled = false;
                CmbPurBillType.Enabled = false;
                cmbtds.Enabled = false;
                this.DTP1.Enabled = false;
                this.DTP2.Enabled = false;
                this.DtPDue.Enabled = false;
                TxtPackingForwardingAmt.ReadOnly = true;
                TxtDiscountAmt.ReadOnly = true;
                TxtFreight.ReadOnly = true;
                TxtPartyCode.ReadOnly = true;
                TxtPartyName.ReadOnly = true;
                TxtPartyCode.Enabled = false;
                TxtPartyName.Enabled = false;
                txtTds30kvalue.ReadOnly = true;
                txtTdsAdvance.ReadOnly = true;
                txttransporter.ReadOnly = true;
                txtMaterial.ReadOnly = true;
                TxtTdsServiceTax.ReadOnly = true;
                txtOthers.ReadOnly = true;
                txtProvisions.ReadOnly = true;
                txtReimbursement.ReadOnly = true;
                TxtCancelReason.ReadOnly = true;
                TxtNarration.ReadOnly = true;
                TxtBillNo.ReadOnly = true;
                TxtBillNo.Enabled = false;
                TxtBillAmt.ReadOnly = true;
                TxtDueDays.ReadOnly = true;
                TxtPartyCode.Enabled = false;
                TxtBillType.Enabled = false;
                ChkTDSRnd.Enabled = false;
                ChkAllBill.Enabled = false;
                ChkRndAmt.Enabled = false;
                ChkCancel.Enabled = false;
                TxtBillBookingAmount.ReadOnly = true;
                txtBillDiffAmt.ReadOnly = true;
                ChkTdsWithoutservice.Enabled = false;
                TxtVoucherDate.ReadOnly = true;
                new FormBorderizer(this.Controls);
                app = 1;
                //CmbPurBillType.DropDownStyle = ComboBoxStyle.DropDownList;
                AccountTotalCal();
                SubTotal();
               

                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Approved")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Not Approved")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmbStatus.Text == "Pending")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
               
                Data = "1";

            }
         }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {


                    FlagG = "PV";
                    TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtVoucherDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                        string strmaxdate = "";
                        strmaxdate = SW.SWGetMaxDate("Tbl_PurchaseBillHd", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                        if (strmaxdate.ToString() != "")
                            TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                    }
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");

                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                    //FlagG = "PV";
                    //txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM");
                    //_intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    //TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    //TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    //TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
            }
        }
        private void CodeGennew()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                if (TxtVoucherDate.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                    {

                        FlagG = "PV";
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                        if (MdlAuto.AccSerialNo == 0)
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            _intIncNo = SW.SWGetMaxCode1("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                        }
                        TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                        TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    }
                    else
                    {
                        TxtVoucherDate.Text = "";
                        MessageBox.Show("Voucher Date Should be Within the Accounting Year");
                    }
                    //FlagG = "PV";
                    //txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    //_intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    //TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    //TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
            DataTable DtService = new DataTable();
            DataTable DtServiceAllocate = new DataTable();
            if (StrAction == "Save")
            {
                FlagG = "PV";
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                if (MdlAuto.AccSerialNo == 0)
                {
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                else if (MdlAuto.AccSerialNo == 1)
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PurchaseBillHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                }
                TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;


            }

            DtService.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtService.Columns.Add(new DataColumn("ServiceCode", typeof(string)));
            DtService.Columns.Add(new DataColumn("ServiceName", typeof(string)));
            DtService.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtService.Columns.Add(new DataColumn("AccountLedger", typeof(string)));
            DtService.Columns.Add(new DataColumn("GstPercentage", typeof(string)));
            DtService.Columns.Add(new DataColumn("CGstPercentage", typeof(string)));
            DtService.Columns.Add(new DataColumn("CGstAmount", typeof(string)));
            DtService.Columns.Add(new DataColumn("SGstPercentage", typeof(string)));
            DtService.Columns.Add(new DataColumn("SGstAmount", typeof(string)));
            DtService.Columns.Add(new DataColumn("IGstPercentage", typeof(string)));
            DtService.Columns.Add(new DataColumn("IGstAmount", typeof(string)));
            DtService.Columns.Add(new DataColumn("UGstPercentage", typeof(string)));
            DtService.Columns.Add(new DataColumn("UGstAmount", typeof(string)));
            DtService.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
            DtService.Columns.Add(new DataColumn("CGSTLedgerCode", typeof(string)));
            DtService.Columns.Add(new DataColumn("SGSTLedgerCode", typeof(string)));
            DtService.Columns.Add(new DataColumn("IGSTLedgerCode", typeof(string)));
            DtService.Columns.Add(new DataColumn("UTGSTLedgerCode", typeof(string)));
            DtService.Columns.Add(new DataColumn("SlNo", typeof(int)));
            String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;

            DataRow DRowSer = null;
            for (int i = 0; i < GrdService.RowCount - 1; i++)
            {
                DRowSer = DtService.NewRow();
                DRowSer["VoucherNo"] = Convert.ToString(com);
                DRowSer["ServiceCode"] = Convert.ToString(GrdService.Rows[i].Cells[0].Value);
                DRowSer["ServiceName"] = Convert.ToString(GrdService.Rows[i].Cells[1].Value);
                DRowSer["Amount"] = Convert.ToString(GrdService.Rows[i].Cells[2].Value);
                DRowSer["AccountLedger"] = Convert.ToString(GrdService.Rows[i].Cells[4].Value);
                DRowSer["GstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[5].Value);
                DRowSer["CGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[6].Value);
                DRowSer["CGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[7].Value);
                DRowSer["SGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[8].Value);
                DRowSer["SGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[9].Value);
                DRowSer["IGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[10].Value);
                DRowSer["IGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[11].Value);
                DRowSer["UGstPercentage"] = Convert.ToString(GrdService.Rows[i].Cells[12].Value);
                DRowSer["UGstAmount"] = Convert.ToString(GrdService.Rows[i].Cells[13].Value);
                DRowSer["TotalAmount"] = Convert.ToString(GrdService.Rows[i].Cells[14].Value);
                DRowSer["CGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[15].Value);
                DRowSer["SGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[16].Value);
                DRowSer["IGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[17].Value);
                DRowSer["UTGSTLedgerCode"] = Convert.ToString(GrdService.Rows[i].Cells[18].Value);
                DRowSer["SlNo"] = Convert.ToInt32(i + 1);
                DtService.Rows.Add(DRowSer);
                DtServiceAllocate = DtService;
            }

            String salHead = "", Narration;
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            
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
            DtData.Columns.Add(new DataColumn("AdvisedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShortageQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RejectQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ChkInKgs", typeof(string)));
            DtData.Columns.Add(new DataColumn("BilledQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("RejectedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdGRN.RowCount - 1; i++)
            {
                DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
                ch1 = (DataGridViewCheckBoxCell)GrdGRN.Rows[GrdGRN.Rows[i].Index].Cells[0];
                String Inkgs;
                
                if (Convert.ToString(GrdGRN.Rows[i].Cells["Select"].Value) == "True")
                {
                    Inkgs = "1";
                }
                else
                {
                    Inkgs = "0";
                }
                String strLabour;
                if (Convert.ToString(GrdGRN.Rows[i].Cells["Labour"].Value) == "True")
                {
                    strLabour = "1";
                }
                else
                {
                    strLabour = "0";
                }
                if (Inkgs == "1")
                {
                  
                        DRow = DtData.NewRow();
                        DRow["VoucherNo"] = Convert.ToString(com);
                        DRow["CheckSelect"] = "1";
                        DRow["GrnNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["GRNNo"].Value);
                        DRow["DcNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["DCBillNo"].Value);
                        DRow["DcDate"] = Convert.ToString(GrdGRN.Rows[i].Cells["DCBillDate"].Value);
                        DRow["BillNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["BillNo"].Value);
                        DRow["BillDate"] = Convert.ToString(GrdGRN.Rows[i].Cells["BillDate"].Value);
                        DRow["MaterialCode"] = Convert.ToString(GrdGRN.Rows[i].Cells["MaterialCode"].Value);
                        DRow["MaterialName"] = Convert.ToString(GrdGRN.Rows[i].Cells["MaterialName"].Value);
                        DRow["AdvisedQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["AdvisedQty"].Value);
                        DRow["ReceivedQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value);
                        DRow["ShortageQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["ShortageQty"].Value);
                        DRow["UOM"] = Convert.ToString(GrdGRN.Rows[i].Cells["UOM"].Value);
                        DRow["Rate"] = Convert.ToString(GrdGRN.Rows[i].Cells["Rate"].Value);
                        DRow["PoNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["PONo"].Value);
                        DRow["RejectQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["RejectedQuantity"].Value);
                        DRow["ChkInKgs"] = strLabour;
                        DRow["BilledQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["BilledQty"].Value);
                        DRow["RejectedQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["RejQty"].Value);
                        DRow["SlNo"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                   
                } 
            DtData2.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AdvisedQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ShortageQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RateDiff", typeof(string)));
            DtData2.Columns.Add(new DataColumn("DiscountPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AccRate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AccAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceRate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AccountLedger", typeof(string)));
            DtData2.Columns.Add(new DataColumn("GstPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CGstPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CGstAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SGstPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SGstAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("IGstPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("IGstAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("UGstPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("UGstAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CGSTLedgerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SGSTLedgerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("IGSTLedgerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("UTGSTLedgerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RejectQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("PackingAndForwarding", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Freight", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataRow DRow2 = null;
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["MatCode"].Value)))
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["VoucherNo"] = Convert.ToString(com);
                    DRow2["MaterialCode"] = Convert.ToString(GrdBill.Rows[i].Cells["MatCode"].Value);
                    DRow2["MaterialName"] = Convert.ToString(GrdBill.Rows[i].Cells["MatName"].Value);
                    DRow2["AdvisedQty"] = Convert.ToString(GrdBill.Rows[i].Cells["AdQty"].Value);
                    DRow2["ReceivedQty"] = Convert.ToString(GrdBill.Rows[i].Cells["RecQty"].Value);
                    DRow2["ShortageQty"] = Convert.ToString(GrdBill.Rows[i].Cells["ShortQty"].Value);
                    DRow2["Rate"] = Convert.ToString(GrdBill.Rows[i].Cells["Rs"].Value);
                    DRow2["RateDiff"] = Convert.ToString(GrdBill.Rows[i].Cells["RateDiff"].Value);
                    DRow2["DiscountPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells["Discount"].Value);
                    DRow2["Amount"] = Convert.ToString(GrdBill.Rows[i].Cells["Amt"].Value);
                    DRow2["AccRate"] = Convert.ToString(GrdBill.Rows[i].Cells["AssessableRate"].Value);
                    DRow2["AccAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["AssessableValue"].Value);
                    DRow2["ServiceRate"] = Convert.ToString(GrdBill.Rows[i].Cells["ServiceRate"].Value);
                    DRow2["ServiceAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["ServiceValue"].Value);
                    DRow2["AccountLedger"] = Convert.ToString(GrdBill.Rows[i].Cells["LedgerCode"].Value);
                    DRow2["GstPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells["GSTpercentage"].Value);
                    DRow2["CGstPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells["CGSTPer"].Value);
                    DRow2["CGstAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["CGSTAmount"].Value);
                    DRow2["SGstPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells["SGSTPer"].Value);
                    DRow2["SGstAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["SGSTAmt"].Value);
                    DRow2["IGstPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells["IGSTPer"].Value);
                    DRow2["IGstAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["IGSTAmt"].Value);
                    DRow2["UGstPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells["UGSTPer"].Value);
                    DRow2["UGstAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["UGSTAmount"].Value);
                    DRow2["NetAmount"] = Convert.ToString(GrdBill.Rows[i].Cells["NetAmount"].Value);
                    DRow2["CGSTLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells["CGSTLedgerCode"].Value);
                    DRow2["SGSTLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells["SGSTLedgerCode"].Value);
                    DRow2["IGSTLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells["IGSTLedgerCode"].Value);
                    DRow2["UTGSTLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells["UTGSTLedgerCode"].Value);
                    DRow2["RejectQty"] = Convert.ToString(GrdBill.Rows[i].Cells["RejeQty"].Value);
                    DRow2["PackingAndForwarding"] = Convert.ToString(GrdBill.Rows[i].Cells["PackingForwarding"].Value);
                    DRow2["Freight"] = Convert.ToString(GrdBill.Rows[i].Cells["Freight"].Value);
                    DRow2["SlNo"] = Convert.ToInt32(i + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate1 = DtData2;
                }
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
            String RndAmt, RndTax, RndEd, RndTdsTax,ServiceBased;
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
            string EdIncluded = "0";
            if (ChkEdIncluded.Checked == true)
            {
                EdIncluded = "1";
            }
            else
            {
                EdIncluded = "0";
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
            DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GPB", "Delete");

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
                    //Narration = " Against Bill No " + TxtBillNo.Text;
                    if (string.IsNullOrEmpty(TxtNarration.Text))
                    {
                        Narration = " Against Bill No " + TxtBillNo.Text;
                    }
                    else
                    {
                        Narration = TxtNarration.Text;
                    }

                    if (ByTo == "BY")
                    {
                        dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GPB", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }
                    if (ByTo == "TO")
                    {
                        dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GPB", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }

                }
            }
            else
            {
                DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GPB", "Delete");
            } 

            #endregion
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                dt = BL.InsertNonAccPurchesBill(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, CmbGRN.Text, CmbPurBillType.Text, CmbPartyType.Text, TxtPartyCode.Text, TxtPartyName.Text, TxtBillNo.Text, TxtBillDate.Text,
                   TxtBillAmt.Text, txtBillDiffAmt.Text, TxtDiscountPer.Text, TxtDiscountAmt.Text, txtEdTaxPer.Text, TxtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, CmbSTType.Text,
                   TxtSTPer.Text, TxtSTAmt.Text, RndEd, CmbBillType.Text, TxtTotTax.Text, RndTax, TxtTDSPer.Text, TxtTDSAmt.Text, TxtSCAmt.Text, TxtOcAmt.Text, TxtOtherCharge.Text, TxtGrandTot.Text, TxtNetTot.Text,
                   TxtRndAmt.Text, RndAmt, TxtNarration.Text, TxtVoucherNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtSubTotal.Text,
                   DtAllocate, DtAllocate1, DtAllocate2, FlagType, txtCodeGen.Text, FlagG, RndTdsTax, FormReceived, TxtFormRecvDt.Text, Cancel, TxtCancelReason.Text, TxtPackingForwardingPercent.Text, TxtPackingForwardingAmt.Text,
                   TxtFreight.Text, TxtLocationCode.Text, DtAllocate3,
                   txtTaxablePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtReceipientPer.Text, txtReceipientValue.Text, CboServiceType.Text, txtEDDesCode.Text, txtEdDesName.Text, txtEdAccCode.Text,
                   txtEdAccName.Text, txtCessAccCode.Text, txtCessAccName.Text, txtShCessAccCode.Text, txtShCessAccName.Text, txtTaxDesCode.Text, txttaxDescriptionName.Text, txtTaxAccCode.Text, txtTaxAccName.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text,
                   txtSerTaxDesCode.Text, txtSerTaxDesName.Text, txtServiceTaxPer.Text, txtServiceTaxValue.Text, txtSerCessPer.Text, txtSerCessValue.Text, txtSerShPer.Text, txtSerShValue.Text, cmbtds.Text, txtTdsValue.Text,
                   txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtSerTaxPerAcc.Text, txtServiceTaxValue.Text, txtSerCessPerAcc.Text, txtSerCessAccName.Text, txtSerShCessPerAcc.Text, txtSerShCessAccName.Text, CboSerTaxApplicable.Text,
                   TxtTDSAccCode.Text, TxtTDSAccName.Text, TxtTdsServiceTax.Text, ServiceBased, txtProvisions.Text, txtReimbursement.Text, txtCVDPer.Text, txtCVDAmount.Text, txtAdditionalDuty.Text, EdIncluded, SerTaxEligible
                   , EdInputEligible, SalesInputEligible, DtServiceAllocate, TxtDueDays.Text, TxtDueDt.Text, TxtBillType.Text, TxtBillTypeNo.Text,CmbStatus.Text);
            }
            

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                MessageBox.Show("" + dt.Rows[0][0].ToString()+" ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show("Your Voucher Number is  " + ""+com.ToString()+"", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                Digit();
                //if (MdlAuto.CompanyName == "Umaa Engineers")
                //{

                    //if (GrdGRN.CurrentRow.Cells["Select"].Value.ToString() == "True")
                    //{
                    //    foreach (DataGridViewRow item in this.GrdGRN.Rows)
                    //    {
                    //        if (item.Cells["Select"].Value.ToString() == "True")
                    //        {
                    //            GrdGRN.Rows.RemoveAt(item.Index);
                    //        }
                    //    }
                    //}

                     
                    
                //}

                GrdGRN.Rows.Clear();
               
                GrdBill.Rows.Clear();
                GrdAccount.Rows.Clear();
                GrdService.Rows.Clear();
                DtData4.Rows.Clear();
                //DTP1.Enabled = true;
                TxtPartyCode.Enabled = true;
                chkSaleTaxEligible.Checked = true;
                chkEdEligible.Checked = true;
                ChkSerTaxEligible.Checked = true;
                ChkRndAmt.Checked = true;
                GrdTaxDetails.Rows.Count = 1;
                TxtTotalQty.Clear();
                txtTotAccValue.Clear();
                TxtTotalDebit.Clear();
                TxtTotalCredit.Clear();
                TxtRndAmt.Clear();
                TxtNetTot.Clear();
                TxtTotTax.Clear();
                TxtSubTotal.Clear();
                TxtGrandTot.Clear();
                txtTdsValue.Clear();
                txtTotalSerValue.Clear();
                if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView Report2 = new FrmRptView("Reports//PurchesBill.rpt", ("({Tbl_PurchaseBillHd.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                    Report2.Show();
                }
               
                //TxtVoucherNo.Focus();
            SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
              
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                TxtLocationCode.Focus();
                CmbGRN.Text = "With GRN";
                BtnPending.Enabled = false;
                NBillType.SelectedIndex = -1;
                Combolist();
                 AService = 0.00;
              AService1 = 0.00;
              AService2 = 0.00;
              AService3 = 0.00;
            }
            else
            {
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GPB", "ROLLBACK");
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
                    SW.SWComSearch("Select distinct a.PartyCode,a.PartyName From Tbl_VendorHd as a,Tbl_account as b  where a.PartyCode=b.AccCode  and isnull(inactivestatus,0)=0", "SuppPo", "a.PartyCode", "a.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SubConPo":
                    SW.SWComSearch("Select distinct a.PartyCode,a.PartyName From Tbl_VendorHd as a,Tbl_account as b  where a.PartyCode=b.AccCode and isnull(inactivestatus,0)=0", "SubConPo", "a.PartyCode", "a.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "PurchBill":
                    SW.SWComSearch("select VoucherNo,VoucherDate,PartyCode,PartyName From Tbl_PurchaseBillHd where AccountYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "PurchBill", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PartyCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Material":
                    SW.SWComSearch("select ItemCode,ItemName,UOM From Tbl_ItemHd", "Material", "ItemCode", "ItemName", this, "", "Material Code", "Material Name", "Desc", "Uom", "Uom", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Party":
                    SW.SWComSearch("select distinct PartyCode,PartyName From Tbl_PurchaseBillHd", "Party", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Account":
                    SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and isnull(inactivestatus,0)=0 ", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                case "CostCenter":
                    SW.SWComSearch("select distinct CostCenterCode,CostCenterName from Tbl_CostCenter", "CostCenter", "CostCenterCode", "CostCenterName", this, "", "CostCenter Code", "CostCenter Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ExciseTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where  Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SalesTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where  Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ServiceTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster", "ServiceTax", "TaxCode", "Description", this, "", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "TDSType":
                    SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDSType", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GSTTax":
                    SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='GST'", "GSTTax", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GSTTaxSer":
                    SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='GST'", "GSTTaxSer", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


                case "Service":
                    SW.SWComSearch("Select ServiceCode,ServiceName from tbl_service where  1=1", "Service", "ServiceCode", "ServiceName", this, "Where", "Service Code", "Service Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "BillType":
                    SW.SWComSearch("select distinct BillTypeName from Tbl_billtype where  1=1", "BillType", "BillTypeName", "", this, "Where", "BillType Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                   
                case "SLocation":

                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str = "select distinct a.LocationCode,b.LocationName From Tbl_PurchaseBillHd a,Tbl_Location b,Tbl_PurchaseBillGrnDt c where a.LocationCode=b.LocationCode and a.VoucherNo=c.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str = str + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "c.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str = str + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }

                        SW.SWComSearch(str, "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        string str = "select distinct a.LocationCode,b.LocationName From Tbl_PurchaseBillHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str = str + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str = str + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(str, "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;

                case "SVocherNo":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str1 = "select distinct a.VoucherNo,a.VoucherDate from Tbl_PurchaseBillHd a,Tbl_PurchaseBillGrnDt b where a.VoucherNo=b.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "b.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        SW.SWComSearch(str1, "SVocherNo", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else
                    {
                        string str1 = "select distinct VoucherNo,VoucherDate from Tbl_PurchaseBillHd where AccountYear='" + SW.AccountYear() + "' and VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(str1, "SVocherNo", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");



                    }
                    break;

                case "SPartyCode":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str2 = "select distinct a.PartyCode,a.PartyName from Tbl_PurchaseBillHd a,Tbl_PurchaseBillGrnDt b where a.VoucherNo=b.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "b.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        SW.SWComSearch(str2, "SPartyCode", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    }
                    else
                    {
                        string str2 = "select distinct PartyCode,PartyName from Tbl_PurchaseBillHd  where AccountYear='" + SW.AccountYear() + "' and VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str2 = str2 + "and" + " " + "GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SPartyCode", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;
                case "SGRNType":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str3 = "select distinct a.GrnNo,a.GrnDate,a.name from(select distinct GrnNo,GrnDate,SupplierName as name from Tbl_SupGrnHd union select distinct SCGrnNo,SCGrnDate,SubContName as name from Tbl_SCGrnHd)a,Tbl_PurchaseBillGrnDt b,Tbl_PurchaseBillHd c where a.GrnNo=b.GrnNo and b.VoucherNo=c.VoucherNo and c.AccountYear='" + SW.AccountYear() + "' and c.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "c.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "c.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "c.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "c.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str3 = str3 + "and" + " " + "c.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        SW.SWComSearch(str3, "SGRNType", "a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "a.name", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "SBillNo":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str4 = "select distinct a.BillNo,a.BillDate from Tbl_PurchaseBillHd a,Tbl_PurchaseBillGrnDt b where a.VoucherNo=b.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "b.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        SW.SWComSearch(str4, "SBillNo", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        string str4 = "select distinct BillNo,BillDate from Tbl_PurchaseBillHd where AccountYear='" + SW.AccountYear() + "' and VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str4 = str4 + "and" + " " + "GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }

                        SW.SWComSearch(str4, "SBillNo", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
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
                case "SuppPo":
                     //DataTable DtDisp = new DataTable();
                     //DtDisp = BL.SelectPurDetails(FrmView.listvar, "SelectLastVoucher", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, "", "", "", "");
                     //if (DtDisp.Rows.Count > 0)
                     //{
                     //    DateTime Date = Convert.ToDateTime(DtDisp.Rows[0]["VoucherDate"]);
                     //    Date = Date.AddDays(1);
                     //    if (Date <= Convert.ToDateTime(SW.SWDateNow()))
                     //    {
                     //        DtDisp = BL.SelectDebitNotepending("", "BtnPndProcess", SW.AccountYear(), TxtLocationCode.Text, "", "", "");
                     //        if (DtDisp.Rows.Count > 0)
                     //        {
                     //            MessageBox.Show("Please close all the debit note pending");
                     //            return;
                     //        }
                     //    }
                     //}
                    Digit();
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                     String S1 = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);

                     String S2 = SW.SWGet_Name("CmbTCSType", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);

                     if (Convert.ToString(S2) == "Yes")
                     {

                         if (Convert.ToString(S1) != "")
                         {
                             TxtTCSPer.Text = Convert.ToString(S1);
                         }
                     }
                     else
                     {
                         TxtTCSPer.Text = "0.00";
                     }
                    CmbPurBillType.Text= SW.SWGet_Name("Manufacture", "tbl_vendorhd", "PartyCode", TxtPartyCode.Text);
                    String Days = SW.SWGet_Name("CreditDays", "tbl_vendorhd", "PartyCode", TxtPartyCode.Text);
                    if (Days == "")
                    {
                        TxtDueDays.Text = "0";
                    }
                    else
                    {
                        TxtDueDays.Text = Days;
                    }
                    DisplayDtSupplier(FrmView.listvar);
                     if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                     if (TxtPartyCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                    }
                    GrdGRN.Focus();
                     DataTable dtservice = new DataTable();

                     dtservice = BL.SelectNonAccPurDetails(FrmView.listvar, "AccountServiceTaxNew", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                                    DtTds = BL.SelectNonAccPurDetails(TDSCategory, "TDSTypeCode", MdlAuto.StrAccYear, "", "", "", "", "", "", "");

                                    if (DtTds.Rows.Count > 0)
                                    {
                                        txtTdsTypeCode.Text = DtTds.Rows[0]["TDSTypeCode"].ToString();
                                        txtTdsTypeName.Text = DtTds.Rows[0]["TDSTypeName"].ToString();
                                        //txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text)).ToString();
                                        //changed
                                       
                                       /// txtTdsValue.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                                        //txtTdsValue.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtOtherCharge.Text) +  Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                                        //txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                                        txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                                        //if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                                        //{
                                        //    txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                                        //}
                                        //if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                                        //{
                                        //    txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                                        //}
                                        //if (Convert.ToDouble(txttransporter.Text) > 0)
                                        //{
                                        //    txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txttransporter.Text)).ToString();
                                        //}
                                        //if (Convert.ToDouble(txtMaterial.Text) > 0)
                                        //{
                                        //    txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtMaterial.Text)).ToString();
                                        //}
                                        //if (Convert.ToDouble(txtOthers.Text) > 0)
                                        //{
                                        //    txtTdsValue.Text = (Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtOthers.Text)).ToString();
                                        //}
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
                            CmbPurBillType.Text = SW.SWGet_Name("PurchaseBillType", "Tbl_BillType", "BillTypeName", TxtBillType.Text);
                    //cCmbPartyType.Focus();
                    break;

                case "SubConPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    // DisplayDtSubContractor(FrmView.listvar);
                    //  DisplayDtSupplier(FrmView.listvar);
                    break;

                case "Party":
                    TxtSPartyName.Text = FrmView.listvar;
                    TxtSVocherNo.Clear();
                    break;
                case "BillType":
                    TxtBillType.Text = FrmView.listvar;
                    CmbPurBillType.Text = SW.SWGet_Name("PurchaseBillType", "Tbl_BillType", "BillTypeName", FrmView.listvar);
                    break;
                case "PurchBill":
                    TxtSVocherNo.Text = FrmView.listvar;
                    TxtSPartyName.Clear();
                    break;
                case "Account":
                    int intCount =0;
                    intCount = DtData4.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (GrdAccount.CurrentRow.Cells[1].Value != null)
                            {
                                if (DtData4.Rows[intCount - 1][1].ToString() == GrdAccount.CurrentRow.Cells[1].Value.ToString())
                                {
                                    DtData4.Rows.Remove(DtData4.Rows[intCount - 1]);
                                }
                            }

                            intCount -= 1;
                        }
                    }


                    int RowCount = GrdAccount.RowCount;
                    if ((GrdAccount.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = GrdAccount.RowCount;
                        GrdAccount.Rows.Add();
                        if (RowCount == 1)
                        {
                            GrdAccount.Rows[RowCount - 1].Cells[0].Value = "BY";
                            GrdAccount.Rows[RowCount - 1].Cells[4].Value = "0.00";
                        }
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

                case "GSTTax":
                    RowCount = GrdBill.RowCount;
                    if ((GrdBill.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        GrdBill.Rows[RowCount - 1].Cells["LedgerCode"].Value = FrmView.listvar;
                        GrdBill.Rows[RowCount - 1].Cells["GSTpercentage"].Value = FrmView.ListSubVar1;
                        GrdBill.Rows[RowCount - 1].Cells["CGSTLedgerCode"].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCount - 1].Cells["SGSTLedgerCode"].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCount - 1].Cells["IGSTLedgerCode"].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCount - 1].Cells["UTGSTLedgerCode"].Value = SW.SWGet_Name("AccCode4", "Tbl_TaxMaster", "TaxCode", FrmView.listvar); 
                    }
                    else
                    {
                        GrdBill.CurrentRow.Cells["LedgerCode"].Value = FrmView.listvar;
                        GrdBill.CurrentRow.Cells["GSTpercentage"].Value = FrmView.ListSubVar1;
                        GrdBill.CurrentRow.Cells["CGSTLedgerCode"].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells["SGSTLedgerCode"].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells["IGSTLedgerCode"].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells["UTGSTLedgerCode"].Value = SW.SWGet_Name("AccCode4", "Tbl_TaxMaster", "TaxCode", FrmView.listvar); 
                    }
                    break;

                case "GSTTaxSer":
                    RowCount = GrdService.RowCount;
                    if ((GrdService.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        GrdService.Rows[RowCount - 1].Cells[4].Value = FrmView.listvar;
                        GrdService.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                        GrdService.Rows[RowCount - 1].Cells[15].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.Rows[RowCount - 1].Cells[16].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.Rows[RowCount - 1].Cells[17].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.Rows[RowCount - 1].Cells[18].Value = SW.SWGet_Name("AccCode4", "Tbl_TaxMaster", "TaxCode", FrmView.listvar); 
                    }
                    else
                    {
                        GrdService.CurrentRow.Cells[4].Value = FrmView.listvar;
                        GrdService.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                        GrdService.CurrentRow.Cells[15].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.CurrentRow.Cells[16].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.CurrentRow.Cells[17].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdService.CurrentRow.Cells[18].Value = SW.SWGet_Name("AccCode4", "Tbl_TaxMaster", "TaxCode", FrmView.listvar); 
                    }
                    break;
                    
                case "Material":
                    RowCount = GrdBill.RowCount;
                    if ((GrdBill.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdBill, FrmView.listvar, 0))
                        {
                            RowCount = GrdBill.RowCount;
                            GrdBill.Rows.Add();
                            GrdBill.Rows[RowCount - 1].Cells["MatCode"].Value = FrmView.listvar;
                            GrdBill.Rows[RowCount - 1].Cells["MatName"].Value = FrmView.ListSubVar;
                            GrdBill.Rows[RowCount - 1].Cells["AdQty"].Selected = true;
                            GrdBill.CurrentCell = GrdBill.Rows[RowCount - 1].Cells["AdQty"];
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
                            GrdBill.CurrentRow.Cells["MatCode"].Value = FrmView.listvar;
                            GrdBill.CurrentRow.Cells["MatName"].Value = FrmView.ListSubVar;
                            GrdBill.CurrentRow.Cells["AdQty"].Selected = true;
                            GrdBill.CurrentCell = GrdGRN.CurrentRow.Cells["DCBillNo"];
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
                    LState=SW.SWGet_Name("StateName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                     if (TxtPartyCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                    }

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
                            GrdCostCenter.CurrentCell = GrdBill.Rows[RowCount - 1].Cells["RecQty"];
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
                            GrdBill.CurrentRow.Cells["MatCode"].Value = FrmView.listvar;
                            GrdBill.CurrentRow.Cells["MatName"].Value = FrmView.ListSubVar;
                            //GrdBill.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            GrdBill.CurrentRow.Cells["RecQty"].Selected = true;
                            GrdBill.CurrentCell = GrdGRN.CurrentRow.Cells["DCBillDate"];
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
                    dt = BL.SelectNonAccPurDetails(txtSerTaxDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                        CalculateNetTotal();
                    }
                    break;


                case "ExciseTax":
                    txtEDDesCode.Text = FrmView.listvar;
                    txtEdDesName.Text = FrmView.ListSubVar;
                    dt = BL.SelectNonAccPurDetails(txtEDDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        if (FrmView.listvar == "P00014")
                        {
                            txtCVDPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtEdAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtEdAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        else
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
                        }
                        CalculateNetTotal();
                    }

                    break;
                case "SalesTax":
                    txtTaxDesCode.Text = FrmView.listvar;
                    txttaxDescriptionName.Text = FrmView.ListSubVar;
                    dt = BL.SelectNonAccPurDetails(txtTaxDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtTaxAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtTaxAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;

                case "TDSType":
                    txtTdsTypeCode.Text = FrmView.listvar;
                    txtTdsTypeName.Text = FrmView.ListSubVar;
                    //changed
                   
                    //txtTdsValue.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                   // txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                     txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text)  - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();

                   // txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtOtherCharge.Text)).ToString();
                    //if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txttransporter.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txttransporter.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtMaterial.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtMaterial.Text)).ToString();
                    //}
                    //if (Convert.ToDouble(txtOthers.Text) > 0)
                    //{
                    //    txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtOthers.Text)).ToString();
                    //}
                    dt = BL.SelectNonAccPurDetails(TxtPartyCode.Text, "Company", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["Company"].ToString() != "")
                        {
                            if (dt.Rows[0]["Company"].ToString() == "Company")
                            {
                                DataTable dt1 = new DataTable();
                                dt1 = BL.SelectNonAccPurDetails(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                                dt1 = BL.SelectNonAccPurDetails(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                                dt1 = BL.SelectNonAccPurDetails(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                    CalculateNetTotal();
                    break;

                case "SLocation":

                    txtSLocationCode.Text = FrmView.listvar;
                    txtSLocationName.Text = FrmView.ListSubVar;
                    break;
                case "SVocherNo":
                    TxtSVocherNo.Text = FrmView.listvar;                
                    break;
                case "SPartyCode":
                    TxtSPartyCode.Text = FrmView.listvar;
                    TxtSPartyName.Text = FrmView.ListSubVar;
                    break;
                case "SBillNo":
                    TxtSBillNo.Text = FrmView.listvar;
                    break;
                case "SGRNType":
                    TxtSGRNNo.Text = FrmView.listvar;                
                    break;


            }
        }

        public void DisplayHeaderTable(String Type, String VoucheNo)
        {
            String LocationCode = Convert.ToString(TxtLocationCode.Text);
            DtBill = BL.SelectNonAccPurDetails(VoucheNo, "SelectHd", "", "", "", "", "", "", "", "");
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
                TxtVoucherDate.Text= Convert.ToDateTime(DtBill.Rows[0]["VoucherDate"]).ToString("dd/MM/yyyy");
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
                txtCVDPer.Text = DtBill.Rows[0]["CVDPer"].ToString();
                txtCVDAmount.Text = DtBill.Rows[0]["CVDAmount"].ToString();
                txtAdditionalDuty.Text = DtBill.Rows[0]["AdditionalDuty"].ToString();
                if (DtBill.Rows[0]["EDIncluded"].ToString() == "1")
                {
                    ChkEdIncluded.Checked = true;
                }
                else
                {
                    ChkEdIncluded.Checked = false;
                }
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
                TxtBillType.Text = DtBill.Rows[0]["NBillType"].ToString();
                TxtBillTypeNo.Text = DtBill.Rows[0]["NBillTypeNo"].ToString();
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
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", LocationCode);
                TxtLocationCode.Text = DtBill.Rows[0]["LocationCode"].ToString();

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
                txtProvisions.Text = DtBill.Rows[0]["Provisions"].ToString();
                txtReimbursement.Text = DtBill.Rows[0]["Reimbursement"].ToString();
                if (DtBill.Rows[0]["ChkServiceValueBased"].ToString() == "1")
                {
                    ChkServiceValue.Checked = true;
                }
                else
                {
                    ChkServiceValue.Checked = false;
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
                TxtDueDays.Text = DtBill.Rows[0]["DueDays"].ToString();
                if (Convert.ToString(DtBill.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDt.Text = "";
                }
                else
                {
                    TxtDueDt.Text = Convert.ToDateTime(DtBill.Rows[0]["DueDate"]).ToString("dd/MM/yyyy");
                }
            }
        }
        private void SubTotal()
        {
            Double _Amount, _GridAmount, _TotalAmt, GST = 0.00, GST1 = 0.00, _Tax = 0.00, _Net = 0.00, _TotTax = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00;
            _Amount = 0; _TotalAmt = 0;
            DtAccountDet.Rows.Clear();
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdBill.Rows[i].Cells["Amt"].Value);
                GrdBill.Rows[i].Cells["Amt"].Value = Convert.ToDouble(_Amount);
                _Amount=_Amount+Convert.ToDouble(GrdBill.Rows[i].Cells["PackingForwarding"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["Freight"].Value);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells["Amt"].Value);
                GrdBill.Rows[i].Cells["Amt"].Value = _GridAmount;
                _TotalAmt = _TotalAmt + _GridAmount;
                if (Convert.ToDouble(GrdBill.Rows[i].Cells["GSTpercentage"].Value) > 0.00)
                {
                    if (LState == VState)
                    {
                        GST = Convert.ToDouble(GrdBill.Rows[i].Cells["GSTpercentage"].Value) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = Convert.ToDouble(GrdBill.Rows[i].Cells["GSTpercentage"].Value);
                    }
                }
                else
                {
                    GST = 0.00;
                }
                GrdBill.Rows[i].Cells["CGSTPer"].Value = GST;
                GrdBill.Rows[i].Cells["SGSTPer"].Value = GST;
                GrdBill.Rows[i].Cells["IGSTPer"].Value = GST1;
                //GrdBill[i + 1, 13] = GST;
                //GrdBill[i + 1, 15] = GST;
                //GrdBill[i + 1, 17] = GST1;
                GrdBill.Rows[i].Cells["CGSTAmount"].Value = Math.Round((_Amount * GST) / 100, 2);
                GrdBill.Rows[i].Cells["SGSTAmt"].Value = Math.Round((_Amount * GST) / 100, 2);
                GrdBill.Rows[i].Cells["IGSTAmt"].Value = Math.Round((_Amount * GST1) / 100, 2);
                //GrdBill[i + 1, 14] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 16] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 18] = (_TotalAmt * GST1) / 100;
                CGST = CGST + (_Amount * GST) / 100;
                SGST = SGST + (_Amount * GST) / 100;
                IGST = IGST + (_Amount * GST1) / 100;
                UTGST = 0.00;
                if (string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["UGSTAmount"].Value)))
                {
                    GrdBill.Rows[i].Cells["UGSTAmount"].Value = "0.00";
                }
                _Tax = Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTAmt"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["IGSTAmt"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["UGSTAmount"].Value);
                _Net = Math.Round(_Amount, 2) + _Tax;
                GrdBill.Rows[i].Cells["NetAmount"].Value = Math.Round(_Net, 2);
                //_GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells["NetAmount"].Value);
                //_TotAmt = _TotAmt + _GridAmount;
                //GrdBill[i + 1, 21] = Math.Round(_Net, 2);
                _TotTax = _TotTax + _Tax;


               
               
                string strAccCode = "";
                string strAccName = "";
                string MainCode = "";
                String GSTName = "";
                double amount = 0;
                DataRow DRow8;


                
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells["MatCode"].Value)))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["MatCode"].Value)))
                    {

                        MainCode = Convert.ToString(GrdBill.Rows[i].Cells["LedgerCode"].Value);
                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);

                        int js = 0;
                        if (LState == VState)
                        {
                            js = 2;
                        }
                        else
                        {
                            js = 1;
                        }
                        for (int j = 0; j < js ; j++)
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
                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value);
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "CGST";
                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTAmt"].Value);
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
                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["IGSTAmt"].Value);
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
                else if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells["MatCode"].Value)))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["MatName"].Value)))
                    {

                        MainCode = Convert.ToString(GrdBill.Rows[i].Cells["LedgerCode"].Value);
                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);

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
                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value);
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "CGST";
                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTAmt"].Value);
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
                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["IGSTAmt"].Value);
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

            string LedgerCode = "";
            double amount1 = 0;
            for (int m = 0; m < GrdService.Rows.Count; m++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[0].Cells[0].Value)))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[m].Cells[0].Value)))
                    {

                        LedgerCode = Convert.ToString(GrdService.Rows[m].Cells[4].Value);
                        amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[2].Value);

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
                            string strAccCode = "", strAccName = "", GSTName = "";
                            if (js == 2)
                            {

                                if (!string.IsNullOrEmpty(LedgerCode))
                                {
                                    if (j == 0)
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", LedgerCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "SGST";
                                        amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[9].Value);
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", LedgerCode); ;
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "CGST";
                                        amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[7].Value);
                                    }
                                }
                                else
                                {
                                    strAccCode = ""; strAccName = ""; amount1 = 0.00;
                                }
                            }
                            else
                            {
                                strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", LedgerCode);
                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                GSTName = "IGST";
                                amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[11].Value);
                            }
                            DataRow DRow8;
                            DRow8 = DtAccountDet.NewRow();
                            DRow8["ProductCode"] = Convert.ToString(strAccCode);
                            DRow8["MainGroup"] = Convert.ToString(GSTName);
                            DRow8["AccCode"] = Convert.ToString(strAccCode);
                            DRow8["AccName"] = Convert.ToString(strAccName);
                            DRow8["Value"] = Convert.ToDouble(amount1);
                            DtAccountDet.Rows.Add(DRow8);
                        }
                    }
                }
            }

                int intCount = 0;
                Double Tax = 0.00;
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
                        GrdTaxDetails[intCount+1, 1] = Account.MainGroup;
                        GrdTaxDetails[intCount+1, 2] = Account.AccCode;
                        GrdTaxDetails[intCount+1, 3] = Account.AccName;
                        GrdTaxDetails[intCount+1, 4] = Math.Round(Account.Value,2);                       
                        Tax = Tax + Convert.ToDouble(GrdTaxDetails[intCount + 1, 4]);
                        intCount = intCount + 1;
                    }
                }
                //Double TCSLimit1, TCSAmount = 0.00;
                //if (Convert.ToString(TxtTCSPer.Text) != "0.00")
                //{
                //    String S = SW.SWGet_Name("TCSApplicable", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                //    String S1 = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                //    String S2 = SW.SWGet_Name("TCSLimit", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                //    if (Convert.ToString(S) == "Yes" && Convert.ToString(S2) == "5000000")
                //    {
                //        if (TxtTCSPer.Text != "")
                //        {
                //            DataTable TCSLimit = new DataTable();
                //            TCSLimit = BL.SelectSupplierMaster(TxtPartyCode.Text, "PurchasebillGST", "", "", SW.AccountYear());
                //            Double TcsPer = Convert.ToDouble(TxtTCSPer.Text);
                //            double OverallSubTotal = Convert.ToDouble(TCSLimit.Rows[0]["TCSLimit"]);
                //            double CurrentSubTotal = Convert.ToDouble(TxtNetTot.Text);
                //            Double TCS = OverallSubTotal + CurrentSubTotal;
                //            if (TCS >= 5000000)
                //            {

                //                TCSLimit1 = Convert.ToDouble(TxtNetTot.Text);
                //                TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                //                TxtTCSAmount.Text = (TCSAmount).ToString();

                //                GrdTaxDetails.Rows.Add();
                //                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                //                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = "";
                //                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = "";
                //                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();
                //            }
                //            else
                //            {

                //                TxtTCSAmount.Text = "0.00";

                //            }
                //        }
                //    }
                //    else if (Convert.ToString(S) == "Yes")
                //    {

                //        TxtTCSPer.Text = "0.075";
                //        Double TcsPer = Convert.ToDouble(TxtTCSPer.Text);
                //        TCSLimit1 = Convert.ToDouble(TxtNetTot.Text);
                //        TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                //        TxtTCSAmount.Text = (TCSAmount).ToString();

                //        GrdTaxDetails.Rows.Add();
                //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = "";
                //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = "";
                //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();

                //    }
                //    else if (Convert.ToString(S) == "No")
                //    {
                //        TxtTCSAmount.Text = "0.00";
                //    }
                //    else
                //    {
                //        TxtTCSAmount.Text = "0.00";
                //    }
                //}
                TxtTotTax.Text = Convert.ToString(Convert.ToDouble(Math.Round(Tax, 2).ToString()));
                //TxtTotTax.Text = Math.Round(Tax,2).ToString();
                CalculateNetTotal();
                if (TxtTotTax.Text != "")
                {
                    if (TxtBillAmt.Text != "")
                    {
                        double BillAmt, BillDiffAmt, DiffAmt;
                        BillAmt = 0; BillDiffAmt = 0; DiffAmt = 0;
                        DiffAmt = Convert.ToDouble(TxtBillBookingAmount.Text);

                        //BillAmt = Convert.ToDouble(TxtBillAmt.Text);
                        BillAmt = Convert.ToDouble(TxtBillAmt.Text);
                        BillDiffAmt = (BillAmt - DiffAmt);
                        txtBillDiffAmt.Text = BillDiffAmt.ToString();
                    }
                    //BillAmount();
                }
           
                //GrdTaxDetails.Rows.Count = 1;
                //if (CGST > 0.00)
                //{
                //    GrdTaxDetails.Rows.Add();
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = CGST.ToString();
                //}
                //if (SGST > 0.00)
                //{
                //    GrdTaxDetails.Rows.Add();
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SGST.ToString();
                //}
                //if (IGST > 0.00)
                //{
                //    GrdTaxDetails.Rows.Add();
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString();
                //}
                //if (UTGST > 0.00)
                //{
                //    GrdTaxDetails.Rows.Add();
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UTGST";
                //    GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = UTGST.ToString();
                //}
                SW.SWRowHeaderNocomp(GrdTaxDetails);

                TxtSubTotal.Text = (_TotalAmt.ToString());
                GridCalculateNetTotal();
                CalculateNetTotal();
        }

        public void GST()
        {
            GrdAccount.Rows.Clear();
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                string strAccCode = "";
                string strAccName = "";
                string MainCode = "";
                String GSTName = "";
                double amount = 0;
                DataRow DRow8;


                
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells["MatCode"].Value)))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["MatCode"].Value)))
                    {

                        MainCode = Convert.ToString(GrdBill.Rows[i].Cells["LedgerCode"].Value);
                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);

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
                                        strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", MainCode); 
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "SGST";
                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value);
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); 
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "CGST";
                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTAmt"].Value);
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
                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["IGSTAmt"].Value);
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
            GrdAccount.Rows.Clear();
        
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
                    GrdAccount.Rows.Add();
                    GrdTaxDetails.Rows.Add();
                    GrdAccount.Rows[intCount].Cells[0].Value = "BY";
                    GrdAccount.Rows[intCount].Cells[1].Value = Account.AccCode;
                    GrdAccount.Rows[intCount].Cells[2].Value = Account.AccName;
                    GrdAccount.Rows[intCount].Cells[4].Value = "0";
                    GrdAccount.Rows[intCount].Cells[3].Value = Account.Value;
                  
                    intCount = intCount + 1;
                }
            }


        }
        public void DisplayGRNDetails(String Type2, String VoucheNo)
        {
            AService = 0.00;
            AService1 = 0.00;
            AService2 = 0.00;
            AService3 = 0.00;
            DataTable DtGrn = new DataTable();
            DtGrn = BL.SelectNonAccPurDetails(VoucheNo, "SelectGRN", "", "", "", "", "", "", "", "");
            if (DtGrn.Rows.Count > 0)
            {
                GrdGRN.Rows.Clear();
                for (int i = 0; i < DtGrn.Rows.Count; i++)
                {
                    GrdGRN.Rows.Add();
                    if (DtGrn.Rows[i]["CheckSelect"].ToString() == "1")
                    {
                        GrdGRN.Rows[i].Cells["Select"].Value = true;
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells["Select"].Value = false;
                    }
                    GrdGRN.Rows[i].Cells["GRNNo"].Value = DtGrn.Rows[i]["GrnNo"].ToString();
                    GrdGRN.Rows[i].Cells["DCBillNo"].Value = DtGrn.Rows[i]["DcNo"].ToString();
                    String DcDate = Convert.ToString(DtGrn.Rows[i]["DCDate"].ToString());
                    if (DcDate.ToString() == "")
                    {
                        GrdGRN.Rows[i].Cells["DCBillDate"].Value = "";
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells["DCBillDate"].Value = Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                    }
                    GrdGRN.Rows[i].Cells["BillNo"].Value = DtGrn.Rows[i]["BillNo"].ToString();
                    String BillDate = Convert.ToString(DtGrn.Rows[i]["BillDate"].ToString());
                    if (BillDate.ToString() == "")
                    {
                        GrdGRN.Rows[i].Cells["BillDate"].Value = "";
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells["BillDate"].Value = Convert.ToDateTime(BillDate).ToString("dd/MM/yyyy");
                    }
                    GrdGRN.Rows[i].Cells["MaterialCode"].Value = DtGrn.Rows[i]["MaterialCode"].ToString();
                    GrdGRN.Rows[i].Cells["MaterialName"].Value = DtGrn.Rows[i]["MaterialName"].ToString();
                    GrdGRN.Rows[i].Cells["AdvisedQty"].Value = DtGrn.Rows[i]["AdvisedQty"].ToString();
                    GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value = DtGrn.Rows[i]["ReceivedQty"].ToString();
                    GrdGRN.Rows[i].Cells["ShortageQty"].Value = DtGrn.Rows[i]["ShortageQty"].ToString();

                    if (Convert.ToDouble(DtGrn.Rows[i]["ShortageQty"].ToString()) != 0)
                    {
                        if (Convert.ToDouble(DtGrn.Rows[i]["AdvisedQty"]) < Convert.ToDouble(DtGrn.Rows[i]["ReceivedQty"]))
                        {
                            AService = Convert.ToDouble(Convert.ToDouble(DtGrn.Rows[i]["AdvisedQty"]) * Convert.ToDouble(DtGrn.Rows[i]["Rate"]));
                        }
                        else
                        {
                            AService = Convert.ToDouble(Convert.ToDouble(DtGrn.Rows[i]["ReceivedQty"]) * Convert.ToDouble(DtGrn.Rows[i]["Rate"]));
                        }
                        AService1 = AService1 + AService;
                    }
                    else
                    {
                        if (Convert.ToDouble(DtGrn.Rows[i]["AdvisedQty"]) < Convert.ToDouble(DtGrn.Rows[i]["ReceivedQty"]))
                        {
                            AService = Convert.ToDouble(Convert.ToDouble(DtGrn.Rows[i]["AdvisedQty"]) * Convert.ToDouble(DtGrn.Rows[i]["Rate"]));
                        }
                        else
                        {
                            AService = Convert.ToDouble(Convert.ToDouble(DtGrn.Rows[i]["ReceivedQty"]) * Convert.ToDouble(DtGrn.Rows[i]["Rate"]));
                        }
                        AService2 = AService2 + AService;
                    }
                    AService3 = AService1 + AService2;
                    GrdGRN.Rows[i].Cells["UOM"].Value = DtGrn.Rows[i]["UOM"].ToString();
                    GrdGRN.Rows[i].Cells["Rate"].Value = DtGrn.Rows[i]["Rate"].ToString();
                    GrdGRN.Rows[i].Cells["PONo"].Value = DtGrn.Rows[i]["PoNo"].ToString();
                    GrdGRN.Rows[i].Cells["RejectedQuantity"].Value = DtGrn.Rows[i]["RejectQty"].ToString();
                    if (Convert.ToDouble(DtGrn.Rows[i]["ChkInKgs"].ToString()) == 1)
                    {
                        GrdGRN.Rows[i].Cells["Labour"].Value = true;
                    }
                    else
                    {
                        GrdGRN.Rows[i].Cells["Labour"].Value = false;
                    }
                    //GrdGRN.Rows[i].Cells["Labour"].Value = DtGrn.Rows[i]["ChkInKgs"].ToString();
                    GrdGRN.Rows[i].Cells["BilledQty"].Value = DtGrn.Rows[i]["BilledQty"].ToString();
                    GrdGRN.Rows[i].Cells["RejQty"].Value = DtGrn.Rows[i]["RejectedQty"].ToString();
                }
            }
        }


        public void DisplayItemDetails(String Type3, String VoucheNo)
        {
            DtItems = BL.SelectNonAccPurDetails(VoucheNo, "SelectBill", "", "", "", "", "", "", "", "");
            if (DtItems.Rows.Count > 0)
            {
                GrdBill.Rows.Clear();
                for (int i = 0; i < DtItems.Rows.Count; i++)
                {
                    GrdBill.Rows.Add();
                    GrdBill.Rows[i].Cells["MatCode"].Value = DtItems.Rows[i]["MaterialCode"].ToString();
                    GrdBill.Rows[i].Cells["MatName"].Value = DtItems.Rows[i]["MaterialName"].ToString();
                    GrdBill.Rows[i].Cells["AdQty"].Value = DtItems.Rows[i]["AdvisedQty"].ToString();
                    GrdBill.Rows[i].Cells["RecQty"].Value = DtItems.Rows[i]["ReceivedQty"].ToString();
                    GrdBill.Rows[i].Cells["ShortQty"].Value = DtItems.Rows[i]["ShortageQty"].ToString();
                    GrdBill.Rows[i].Cells["Rs"].Value = DtItems.Rows[i]["Rate"].ToString();
                    GrdBill.Rows[i].Cells["RateDiff"].Value = DtItems.Rows[i]["RateDiff"].ToString();
                    GrdBill.Rows[i].Cells["Discount"].Value = DtItems.Rows[i]["DiscountPercentage"].ToString();
                    GrdBill.Rows[i].Cells["Amt"].Value = DtItems.Rows[i]["Amount"].ToString();
                    GrdBill.Rows[i].Cells["AssessableRate"].Value = DtItems.Rows[i]["AccRate"].ToString();
                    GrdBill.Rows[i].Cells["AssessableValue"].Value = DtItems.Rows[i]["AccAmount"].ToString();
                    GrdBill.Rows[i].Cells["ServiceRate"].Value = DtItems.Rows[i]["ServiceRate"].ToString();
                    GrdBill.Rows[i].Cells["ServiceValue"].Value = DtItems.Rows[i]["ServiceAmount"].ToString();
                    GrdBill.Rows[i].Cells["LedgerCode"].Value = DtItems.Rows[i]["AccountLedger"].ToString();
                    GrdBill.Rows[i].Cells["GSTpercentage"].Value = DtItems.Rows[i]["GstPercentage"].ToString();
                    GrdBill.Rows[i].Cells["CGSTPer"].Value = DtItems.Rows[i]["CGstPercentage"].ToString();
                    GrdBill.Rows[i].Cells["CGSTAmount"].Value = DtItems.Rows[i]["CGstAmount"].ToString();
                    GrdBill.Rows[i].Cells["SGSTPer"].Value = DtItems.Rows[i]["SGstPercentage"].ToString();
                    GrdBill.Rows[i].Cells["SGSTAmt"].Value = DtItems.Rows[i]["SGstAmount"].ToString();
                    GrdBill.Rows[i].Cells["IGSTPer"].Value = DtItems.Rows[i]["IGstPercentage"].ToString();
                    GrdBill.Rows[i].Cells["IGSTAmt"].Value = DtItems.Rows[i]["IGstAmount"].ToString();
                    GrdBill.Rows[i].Cells["UGSTPer"].Value = DtItems.Rows[i]["UGstPercentage"].ToString();
                    GrdBill.Rows[i].Cells["UGSTAmount"].Value = DtItems.Rows[i]["UGstAmount"].ToString();
                    GrdBill.Rows[i].Cells["NetAmount"].Value = DtItems.Rows[i]["NetAmount"].ToString();
                    GrdBill.Rows[i].Cells["CGSTLedgerCode"].Value = DtItems.Rows[i]["SGSTLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells["SGSTLedgerCode"].Value = DtItems.Rows[i]["CGSTLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells["IGSTLedgerCode"].Value = DtItems.Rows[i]["IGSTLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells["UTGSTLedgerCode"].Value = DtItems.Rows[i]["UTGSTLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells["RejeQty"].Value = DtItems.Rows[i]["RejectedQty"].ToString();
                    GrdBill.Rows[i].Cells["PackingForwarding"].Value = DtItems.Rows[i]["PackingAndForwarding"].ToString();
                    GrdBill.Rows[i].Cells["Freight"].Value = DtItems.Rows[i]["Freight"].ToString();
                   
                }
                GridCalculate();
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (TxtPartyCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                }

                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                if (TxtPartyCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                }


                SubTotal();
            }
        }

        public void DisplayAccountDetails(String Type4, String VoucheNo)
        {
            DataTable DtAcc = new DataTable();
            DtAcc = BL.SelectNonAccPurDetails(VoucheNo, "SelectAccount", "", "", "", "", "", "", "", "");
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
                DataTable DtGrn = new DataTable();
                DataTable DtGrnInsp = new DataTable();
                SqlConnection con1 = SW.SwotConnection();
                DataSet DS = new DataSet();

                if (ChkAllBill.Checked == false)
                {
                    //DtGrn = BL.SelectNonAccPurDetails("", "GRNPENDINGCHECK1", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, TxtPartyCode.Text, "", "", "");
                    DtGrn = BL.SelectNonAccPurDetails1("", "GRNPENDINGCHECK1", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, TxtPartyCode.Text, "", "", "");

                    //SDA = new SqlDataAdapter("select * from viwPurchaseBillGrn as a where SUBSTRING(a.grnno,len(a.grnno)-8,9)='" + MdlAuto.StrAccYear + "' and a.SupplierCode='" + TxtPartyCode.Text + "' order by GrnNo", con1);
                }
                else
                {
                    DtGrn = BL.SelectNonAccPurDetails("", "GRNPENDINGCHECK2", "", "", "", TxtLocationCode.Text, TxtPartyCode.Text, "", "", "");
                    //  SDA = new SqlDataAdapter("select * from viwPurchaseBillGrn as a where  a.SupplierCode='" + TxtPartyCode.Text + "' order by GrnNo", con1);
                }

                DS.Tables.Clear();
                DS.Tables.Add(DtGrn);
                // SDA.Fill(DS);

                if (DS.Tables[0].Rows.Count > 0)
                {
                    var Results = from row in DS.Tables[0].AsEnumerable()
                                  //where !row.Field<string>("ItemCode").StartsWith("AS")
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        GrdGRN.Rows.Clear();
                        DS.Tables.Clear();
                        DS.Tables.Add(Found);

                        GrdGRN.Rows.Clear();
                        PopUp pop = new PopUp();
                        PopUp.PurchaseBillItem = Found;
                        PopUp.PurchaseBillItem.Columns.Add("Inspection", typeof(System.String));
                        PopUp.PurchaseBillItem.Columns.Add("Selected", typeof(System.String));
                        PopUp.PurchaseBillItem.Columns.Add("DCNO", typeof(System.String));
                        PopUp.PurchaseBillItem.Columns.Add("DCDate", typeof(System.String));
                        PopUp.PurchaseBillItem.Columns.Add("ItemName", typeof(System.String));

                        //if (ChkAllBill.Checked == false)
                        //{
                        //    DtGrnInsp = BL.SelectPurDetails("", "GRNPENDINGCHECK1InspectionPND", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, TxtPartyCode.Text, "", "", "");
                        //}
                        //else
                        //{
                        //    DtGrnInsp = BL.SelectPurDetails("", "GRNPENDINGCHECK2InspectionPND", "", "", "", TxtLocationCode.Text, TxtPartyCode.Text, "", "", "");
                        //}

                        DtGrnInsp.Columns.Add("Inspection", typeof(System.String));
                        DtGrnInsp.Columns.Add("Selected", typeof(System.String));
                        DtGrnInsp.Columns.Add("DCNO", typeof(System.String));
                        DtGrnInsp.Columns.Add("DCDate", typeof(System.String));
                        DtGrnInsp.Columns.Add("ItemName", typeof(System.String));
                        if (MdlAuto.CompanyName == "Umaa Engineers")
                        {
                            foreach (DataRow dr in DtGrnInsp.Rows)
                            {
                                dr["Inspection"] = "1";   // or set it to some other value
                                string strDcNo = "";
                                string strDcDate = "";
                                string strRetdcno = "";
                                strDcNo = SW.SWGet_Name("DcNo", "ViwSupDCNoDate", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                strDcDate = SW.SWGet_Name("DcDate", "ViwSupDCNoDate", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                strRetdcno = SW.SWGet_NameTwo("BillNo", "ViwSuppInspBillNo", "GRNNo", Convert.ToString(dr["GrnNo"]), "chkRetGrn", "1");
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("ScDcNo", "ViwScDcNoDate", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("SCDcDate", "ViwScDcNoDate", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                }
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "ViwSupBillNoDate", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("BillDate", "ViwSupBillNoDate", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                }
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "ViwScBillNoDate", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("BillDate", "ViwScBillNoDate", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                }
                                if (strRetdcno != "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "ViwRetBillNoDate", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("BillDate", "ViwRetBillNoDate", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    if (Convert.ToString(strDcNo) == "")
                                    {
                                        strDcNo = SW.SWGet_Name("ReffNo", "ViwRetReffNoDate", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    }
                                    if (Convert.ToString(strDcDate) == "")
                                    {
                                        strDcDate = SW.SWGet_Name("ReffDate", "ViwRetReffNoDate", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    }

                                }
                                dr["DCNO"] = strDcNo;
                                if (Convert.ToString(strDcDate) == "")
                                {
                                    dr["DCNO"] = "";
                                }
                                else
                                {
                                    dr["DCDate"] = Convert.ToDateTime(strDcDate).ToString("dd/MM/yyyy");
                                }

                            }
                        }
                        else
                        {

                            foreach (DataRow dr in DtGrnInsp.Rows)
                            {
                                dr["Inspection"] = "1";   // or set it to some other value
                                string strDcNo = "";
                                string strDcDate = "";
                                string strRetdcno = "";
                                strDcNo = SW.SWGet_Name("DcNo", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                strDcDate = SW.SWGet_Name("DcDate", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                strRetdcno = SW.SWGet_NameTwo("BillNo", "TBL_SUPPINSPHD", "GRNNo", Convert.ToString(dr["GrnNo"]), "chkRetGrn", "1");
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("ScDcNo", "Tbl_SCGrnHd", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("SCDcDate", "Tbl_SCGrnHd", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                }
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("BillDate", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(dr["GrnNo"]));
                                }
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "Tbl_SCGrnHd", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("BillDate", "Tbl_SCGrnHd", "SCGrnNo", Convert.ToString(dr["GrnNo"]));
                                }
                                if (strRetdcno != "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "Tbl_RetGrnHd", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    strDcDate = SW.SWGet_Name("BillDate", "Tbl_RetGrnHd", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    if (Convert.ToString(strDcNo) == "")
                                    {
                                        strDcNo = SW.SWGet_Name("ReffNo", "Tbl_RetGrnHd", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    }
                                    if (Convert.ToString(strDcDate) == "")
                                    {
                                        strDcDate = SW.SWGet_Name("ReffDate", "Tbl_RetGrnHd", "GRNNo", Convert.ToString(dr["GrnNo"]));
                                    }

                                }
                                dr["DCNO"] = strDcNo;
                                if (Convert.ToString(strDcDate) == "")
                                {
                                    dr["DCNO"] = "";
                                }
                                else
                                {
                                    dr["DCDate"] = Convert.ToDateTime(strDcDate).ToString("dd/MM/yyyy");
                                }

                            }

                        }

                        if (DtGrnInsp.Rows.Count > 0)
                        {
                            var result1 = PopUp.PurchaseBillItem.AsEnumerable()
                                        .Union(DtGrnInsp.AsEnumerable()).CopyToDataTable();
                            PopUp.PurchaseBillItem = result1.AsDataView().ToTable();
                        }

                        foreach (DataRow dr in PopUp.PurchaseBillItem.Rows)
                        {
                            //need to set value to Selected column
                            dr["Selected"] = "0";   // or set it to some other value
                        }
                        if (PopUp.PurchaseBillItem.Rows.Count > 0)
                        {
                            BtnPending.Enabled = true;
                        }
                        else
                        {
                            BtnPending.Enabled = false;
                        }


                        if (MdlAuto.CompanyName == "Umaa Engineers")
                        {
                            for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                            {
                                GrdGRN.Rows.Add();
                                GrdGRN.Rows[i].Cells["GRNNo"].Value = DS.Tables[0].Rows[i]["GRNNo"].ToString();

                                string strDcNo = "";
                                string strDcDate = "";
                                string strRetdcno = "";
                                strDcNo = SW.SWGet_Name("DcNo", "ViwSupDCNoDate", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                strDcDate = SW.SWGet_Name("DcDate", "ViwSupDCNoDate", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());


                                 //strRetdcno = SW.SWGet_NameTwo("BillNo", "TBL_SUPPINSPHD", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "chkRetGrn", "1");

                                //new
                                strRetdcno = SW.SWGet_NameThree("BillNo", "ViwSuppInspBillNo", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "chkRetGrn", "1", "SuppCode", TxtPartyCode.Text);
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("ScDcNo", "ViwScDcNoDate", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    strDcDate = SW.SWGet_Name("SCDcDate", "ViwScDcNoDate", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                }
                                    if (strDcNo == "")
                                    {
                                        strDcNo = SW.SWGet_Name("BillNo", "ViwSupBillNoDate", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                        strDcDate = SW.SWGet_Name("BillDate", "ViwSupBillNoDate", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    }
                                    if (strDcNo == "")
                                    {
                                        strDcNo = SW.SWGet_Name("BillNo", "ViwScBillNoDate", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                        strDcDate = SW.SWGet_Name("BillDate", "ViwScBillNoDate", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    }
                                    if (strRetdcno != "")
                                    {
                                        strDcNo = SW.SWGet_Name("ReffNo", "ViwRetReffNoDate", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                        strDcDate = SW.SWGet_Name("ReffDate", "ViwRetReffNoDate", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                        if (Convert.ToString(strDcNo) == "")
                                        {
                                            strDcNo = SW.SWGet_Name("BillNo", "ViwRetBillNoDate", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                        }
                                        if (Convert.ToString(strDcDate) == "")
                                        {
                                            strDcDate = SW.SWGet_Name("BillDate", "ViwRetBillNoDate", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                        }
                                    }
                                    GrdGRN.Rows[i].Cells["DCBillNo"].Value = strDcNo;
                                    if (Convert.ToString(strDcDate) == "")
                                    {
                                        GrdGRN.Rows[i].Cells["DCBillDate"].Value = "";
                                    }
                                    else
                                    {
                                        GrdGRN.Rows[i].Cells["DCBillDate"].Value = Convert.ToDateTime(strDcDate).ToString("dd/MM/yyyy");
                                    }

                                    GrdGRN.Rows[i].Cells["MaterialCode"].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                                    GrdGRN.Rows[i].Cells["MaterialName"].Value = SW.SWGet_Name("ItemName", "ViwAccountItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());

                                    GrdGRN.Rows[i].Cells["AdvisedQty"].Value = DS.Tables[0].Rows[i]["AdvisedQty"].ToString();
                                    GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                                    GrdGRN.Rows[i].Cells["ShortageQty"].Value = DS.Tables[0].Rows[i]["ShortageQty"].ToString();
                                    string RejQty = SW.SWGet_NameTwo("Rejqty", "ViwGetRejQty", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "Itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                                    String Flag = SW.SWGet_NameTwo("flag", "ViwGetRejQty", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "Itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                                    if (RejQty != "" && Flag == "SC")
                                    {
                                        GrdGRN.Rows[i].Cells["RejQty"].Value = Convert.ToString(RejQty);
                                        GrdGRN.Rows[i].Cells["AdvisedQty"].Value = Convert.ToDouble(DS.Tables[0].Rows[i]["AdvisedQty"]) - Convert.ToDouble(RejQty);
                                    }
                                    else
                                    {
                                        GrdGRN.Rows[i].Cells["RejQty"].Value = Convert.ToString(RejQty);
                                        GrdGRN.Rows[i].Cells["AdvisedQty"].Value = DS.Tables[0].Rows[i]["AdvisedQty"].ToString();
                                    }
                                    GrdGRN.Rows[i].Cells["UOM"].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                                    GrdGRN.Rows[i].Cells["Rate"].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                                    GrdGRN.Rows[i].Cells["PONo"].Value = DS.Tables[0].Rows[i]["PoNo"].ToString();



                                    IEnumerable<DataRow> rows = PopUp.PurchaseBillItem.Rows.Cast<DataRow>().Where(e => (e["GrnNo"].ToString() == Convert.ToString(GrdGRN.Rows[i].Cells["GRNNo"].Value) && e["ItemCode"].ToString() == Convert.ToString(GrdGRN.Rows[i].Cells["MaterialCode"].Value) && e["PoNo"].ToString() == Convert.ToString(GrdGRN.Rows[i].Cells["PONo"].Value)));
                                    rows.ToList().ForEach(r => r.SetField("DCNO", strDcNo));
                                    rows.ToList().ForEach(r => r.SetField("DCDate", Convert.ToString(GrdGRN.Rows[i].Cells["DCBillDate"].Value)));
                                    rows.ToList().ForEach(r => r.SetField("ItemName", Convert.ToString(GrdGRN.Rows[i].Cells["MaterialName"].Value)));
                                    rows.ToList().ForEach(r => r.SetField("Inspection", Convert.ToString(0)));

                                   // GrdGRN.Rows[i].Cells["Rate"].ReadOnly = true;
                                    GrdGRN.Rows[i].Cells["Rate"].ReadOnly = false;

                                    //if (DS.Tables[0].Rows[i]["PoNo"].ToString() == "")
                                    //{
                                    //    GrdGRN.Rows[i].Cells[12].ReadOnly = false;
                                    //}
                                    //else
                                    //{
                                    //    GrdGRN.Rows[i].Cells[12].ReadOnly = true;
                                    //}

                                    if (DS.Tables[0].Rows[i]["Labour"].ToString() == "0.00")
                                    {
                                        GrdGRN.Rows[i].Cells["Labour"].Value = false;
                                    }
                                    else
                                    {
                                        GrdGRN.Rows[i].Cells["Labour"].Value = true;
                                    }
                                    if (Convert.ToInt16(DS.Tables[0].Rows[i]["MDAFLAG"].ToString()) == 1)
                                    {
                                        GrdGRN.Rows[i].Cells["AdvisedQty"].Value = Convert.ToString(Convert.ToDouble(DS.Tables[0].Rows[i]["AdvisedQty"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["MDAQty"].ToString()));

                                        GrdGRN.Rows[i].Cells["BilledQty"].Value = Convert.ToString(Convert.ToDouble(DS.Tables[0].Rows[i]["ReceivedQty"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["MDAQty"].ToString()));
                                    }
                                    else
                                    {
                                        GrdGRN.Rows[i].Cells["BilledQty"].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                                    }
                                }
                            
                        }
                        else
                        {

                            for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                            {
                                GrdGRN.Rows.Add();
                                GrdGRN.Rows[i].Cells["GRNNo"].Value = DS.Tables[0].Rows[i]["GRNNo"].ToString();

                                string strDcNo = "";
                                string strDcDate = "";
                                string strRetdcno = "";
                                strDcNo = SW.SWGet_Name("DcNo", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                strDcDate = SW.SWGet_Name("DcDate", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                // strRetdcno = SW.SWGet_NameTwo("BillNo", "TBL_SUPPINSPHD", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "chkRetGrn", "1");
                                strRetdcno = SW.SWGet_NameThree("BillNo", "TBL_SUPPINSPHD", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "chkRetGrn", "1", "SuppCode", TxtPartyCode.Text);
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("ScDcNo", "Tbl_SCGrnHd", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    strDcDate = SW.SWGet_Name("SCDcDate", "Tbl_SCGrnHd", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                }
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    strDcDate = SW.SWGet_Name("BillDate", "Tbl_SupGrnHd", "GrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                }
                                if (strDcNo == "")
                                {
                                    strDcNo = SW.SWGet_Name("BillNo", "Tbl_SCGrnHd", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    strDcDate = SW.SWGet_Name("BillDate", "Tbl_SCGrnHd", "SCGrnNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                }
                                if (strRetdcno != "")
                                {
                                    strDcNo = SW.SWGet_Name("ReffNo", "Tbl_RetGrnHd", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    strDcDate = SW.SWGet_Name("ReffDate", "Tbl_RetGrnHd", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    if (Convert.ToString(strDcNo) == "")
                                    {
                                        strDcNo = SW.SWGet_Name("BillNo", "Tbl_RetGrnHd", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    }
                                    if (Convert.ToString(strDcDate) == "")
                                    {
                                        strDcDate = SW.SWGet_Name("BillDate", "Tbl_RetGrnHd", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString());
                                    }
                                }
                                GrdGRN.Rows[i].Cells["DCBillNo"].Value = strDcNo;
                                if (Convert.ToString(strDcDate) == "")
                                {
                                    GrdGRN.Rows[i].Cells["DCBillDate"].Value = "";
                                }
                                else
                                {
                                    GrdGRN.Rows[i].Cells["DCBillDate"].Value = Convert.ToDateTime(strDcDate).ToString("dd/MM/yyyy");
                                }

                                GrdGRN.Rows[i].Cells["MaterialCode"].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                                GrdGRN.Rows[i].Cells["MaterialName"].Value = SW.SWGet_Name("ItemName", "ViwAccountItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());

                                GrdGRN.Rows[i].Cells["AdvisedQty"].Value = DS.Tables[0].Rows[i]["AdvisedQty"].ToString();
                                GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                                GrdGRN.Rows[i].Cells["ShortageQty"].Value = DS.Tables[0].Rows[i]["ShortageQty"].ToString();
                                string RejQty = SW.SWGet_NameTwo("Rejqty", "ViwGetRejQty", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "Itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                                String Flag = SW.SWGet_NameTwo("flag", "ViwGetRejQty", "GRNNo", DS.Tables[0].Rows[i]["GRNNo"].ToString(), "Itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                                if (RejQty != "" && Flag == "SC")
                                {
                                    GrdGRN.Rows[i].Cells["RejQty"].Value = Convert.ToString(RejQty);
                                    GrdGRN.Rows[i].Cells["AdvisedQty"].Value = Convert.ToDouble(DS.Tables[0].Rows[i]["AdvisedQty"]) - Convert.ToDouble(RejQty);
                                }
                                else
                                {
                                    GrdGRN.Rows[i].Cells["RejQty"].Value = Convert.ToString(RejQty);
                                    GrdGRN.Rows[i].Cells["AdvisedQty"].Value = DS.Tables[0].Rows[i]["AdvisedQty"].ToString();
                                }
                                GrdGRN.Rows[i].Cells["UOM"].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                                GrdGRN.Rows[i].Cells["Rate"].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                                GrdGRN.Rows[i].Cells["PONo"].Value = DS.Tables[0].Rows[i]["PoNo"].ToString();



                                IEnumerable<DataRow> rows = PopUp.PurchaseBillItem.Rows.Cast<DataRow>().Where(e => (e["GrnNo"].ToString() == Convert.ToString(GrdGRN.Rows[i].Cells["GRNNo"].Value) && e["ItemCode"].ToString() == Convert.ToString(GrdGRN.Rows[i].Cells["MaterialCode"].Value) && e["PoNo"].ToString() == Convert.ToString(GrdGRN.Rows[i].Cells["PONo"].Value)));
                                rows.ToList().ForEach(r => r.SetField("DCNO", strDcNo));
                                rows.ToList().ForEach(r => r.SetField("DCDate", Convert.ToString(GrdGRN.Rows[i].Cells["DCBillDate"].Value)));
                                rows.ToList().ForEach(r => r.SetField("ItemName", Convert.ToString(GrdGRN.Rows[i].Cells["MaterialName"].Value)));
                                rows.ToList().ForEach(r => r.SetField("Inspection", Convert.ToString(0)));

                                GrdGRN.Rows[i].Cells["Rate"].ReadOnly = true;

                                //if (DS.Tables[0].Rows[i]["PoNo"].ToString() == "")
                                //{
                                //    GrdGRN.Rows[i].Cells[12].ReadOnly = false;
                                //}
                                //else
                                //{
                                //    GrdGRN.Rows[i].Cells[12].ReadOnly = true;
                                //}

                                if (DS.Tables[0].Rows[i]["Labour"].ToString() == "0.00")
                                {
                                    GrdGRN.Rows[i].Cells["Labour"].Value = false;
                                }
                                else
                                {
                                    GrdGRN.Rows[i].Cells["Labour"].Value = true;
                                }
                                if (Convert.ToInt16(DS.Tables[0].Rows[i]["MDAFLAG"].ToString()) == 1)
                                {
                                    GrdGRN.Rows[i].Cells["AdvisedQty"].Value = Convert.ToString(Convert.ToDouble(DS.Tables[0].Rows[i]["AdvisedQty"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["MDAQty"].ToString()));

                                    GrdGRN.Rows[i].Cells["BilledQty"].Value = Convert.ToString(Convert.ToDouble(DS.Tables[0].Rows[i]["ReceivedQty"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["MDAQty"].ToString()));
                                }
                                else
                                {
                                    GrdGRN.Rows[i].Cells["BilledQty"].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                                }
                            }
                        }
                    }
                    con1.Close();


                }
            }
         
        }
        private void TxtBillDate_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void TxtVoucherDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                //LblDate.Visible = true;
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
            
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtPurchBillType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                 if (Data != "1")
                {
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbGRN.Text != "")
                    {
                        //if (CmbPartyType.Text == "Supplier")
                        //{
                        Callsearch("SuppPo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                        FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    if (CmbPartyType.Text == "SubContractor")
                        //    {
                        //        Callsearch("SubConPo");
                        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBill");
                        //        FrmV.Show(this);
                        //    }
                        }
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
                if (Data != "1")
                {
                if (CmbGRN.Text != "")
                {
                    //if (CmbPartyType.Text == "Supplier")
                    //{
                    Callsearch("SuppPo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                    FrmV.Show(this);
                    e.Handled = true;
                    //}
                    //else
                    //{
                    //    Callsearch("SubConPo");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBill");
                    //    FrmV.Show(this);
                    //    e.Handled = true;
                    }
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
                if (Data != "1")
                {
                    if (CmbGRN.Text != "")
                    {
                        //if (CmbPartyType.Text == "Supplier")
                        //{
                        Callsearch("SuppPo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                        FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    Callsearch("SubConPo");
                        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBill");
                        //    FrmV.Show(this);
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
                if (GrdGRN.CurrentRow.Cells["GRNNo"].Value != null || Convert.ToString(GrdGRN.CurrentRow.Cells["GRNNo"].Value) != "")
                {
                    GrdGRN.CurrentRow.Cells["Select"].ReadOnly = false;
                }
                else
                {
                    GrdGRN.CurrentRow.Cells["Select"].ReadOnly = true;
                }

                if (StrAction == "View")
                {
                    GrdGRN.CurrentRow.Cells["Select"].ReadOnly = true;
                }
                else
                {
                    if (CmbGRN.Text == "With GRN")
                    {
                        if (GrdGRN.CurrentRow.Cells["GRNNo"].Value != null || Convert.ToString(GrdGRN.CurrentRow.Cells["GRNNo"].Value) != "")
                        {
                            GrdGRN.CurrentRow.Cells["Select"].ReadOnly = false;
                            GrdGRN.CurrentRow.Cells["Rate"].ReadOnly = true;
                        }
                        else
                        {
                            GrdGRN.CurrentRow.Cells["Select"].ReadOnly = true;
                            GrdGRN.CurrentRow.Cells["Rate"].ReadOnly = true;
                        }
                        GrdGRN.CurrentRow.Cells["Labour"].ReadOnly = false;
                    }
                    else if (CmbGRN.Text == "Without GRN")
                    {
                        GrdGRN.CurrentRow.Cells["Labour"].ReadOnly = true;
                       GrdGRN.CurrentRow.Cells["MaterialCode"].ReadOnly = false;
                       GrdGRN.CurrentRow.Cells["MaterialName"].ReadOnly = false;
                       GrdGRN.CurrentRow.Cells["AdvisedQty"].ReadOnly = false;
                       GrdGRN.CurrentRow.Cells["ReceivedQuantity"].ReadOnly= false;
                       GrdGRN.CurrentRow.Cells["Rate"].ReadOnly = true;
                        GrdGRN.CurrentRow.Cells["ShortageQty"].ReadOnly= false;
                        if (GrdGRN.CurrentRow.Cells["MaterialCode"].Value != null || Convert.ToString(GrdGRN.CurrentRow.Cells["MaterialCode"].Value) != "")
                        {
                            GrdGRN.CurrentRow.Cells["Select"].ReadOnly = false;
                        }
                        else
                        {
                            GrdGRN.CurrentRow.Cells["Select"].ReadOnly = true;
                        }
                    }
                    else
                    {
                       GrdGRN.CurrentRow.Cells["MaterialCode"].ReadOnly = true;
                       GrdGRN.CurrentRow.Cells["MaterialName"].ReadOnly = true;
                       GrdGRN.CurrentRow.Cells["AdvisedQty"].ReadOnly = true;
                       GrdGRN.CurrentRow.Cells["ReceivedQuantity"].ReadOnly= true;
                        GrdGRN.CurrentRow.Cells["ShortageQty"].ReadOnly= true;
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
                if (GrdBill.CurrentCell.ColumnIndex == 6)
                {
                    if (GrdBill.CurrentRow.Cells["MatCode"].Value != "")
                    {
                        if (CmbGRN.Text == "With GRN" && dtcal != null)
                        {
                            var result = from tab in dtcal.AsEnumerable()
                                         where ((tab.Field<string>("ItemCode") == GrdBill.CurrentRow.Cells["MatCode"].Value))
                                         group tab by new { ItemCode = tab.Field<string>("ItemCode") }
                                             into groupDt
                                             select new
                                             {
                                                 ItemCode = groupDt.Key.ItemCode,
                                                 Rate = groupDt.Sum((r) => decimal.Parse(r["Rate"].ToString()))
                                             };
                            DataTable dt1 = new DataTable();
                            dt1.Columns.Add("ItemCode", typeof(string));
                            dt1.Columns.Add("Rate", typeof(double));
                            foreach (var item in result)
                            {
                                dt1.Rows.Add(item.ItemCode, item.Rate);
                            }
                       // GrdBill.CurrentRow.Cells["RateDiff"].Value = Convert.ToDouble(GrdBill.CurrentRow.Cells["Rs"].Value) - Convert.ToDouble(dt1.Rows[0]["Rate"].ToString());
                            
                        }
                    }
                }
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
                if (CmbGRN.Text == "Without GRN")
                {
                    GrdBill.CurrentRow.Cells["MatCode"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["MatName"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["AdQty"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["RecQty"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["ShortQty"].ReadOnly = false;
                    //GrdBill.CurrentRow.Cells["Rs"].ReadOnly= false;
                    GrdBill.CurrentRow.Cells["RateDiff"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["Discount"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["Amt"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["AssessableRate"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["AssessableValue"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["ServiceRate"].ReadOnly = false;
                   GrdBill.CurrentRow.Cells["ServiceValue"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["GSTpercentage"].ReadOnly = true;
                  
                }
                else
                {
                    GrdBill.CurrentRow.Cells["MatCode"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["MatName"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["AdQty"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["RecQty"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["ShortQty"].ReadOnly = true;
                    //GrdBill.CurrentRow.Cells["Rs"].ReadOnly= false;
                    GrdBill.CurrentRow.Cells["RateDiff"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["Discount"].ReadOnly = false;
                    GrdBill.CurrentRow.Cells["Amt"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["AssessableRate"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["AssessableValue"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["ServiceRate"].ReadOnly = false;
                   GrdBill.CurrentRow.Cells["ServiceValue"].ReadOnly = true;
                    GrdBill.CurrentRow.Cells["GSTpercentage"].ReadOnly = true;
                   
                   
                }
                GridCalculate();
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

        private void GrdBill_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblBillHelp.Visible = false;
                if (GrdBill.CurrentCell.ColumnIndex == 0)
                {
                    //LblHelp1.Visible = false;
                }

                if (GrdBill.CurrentCell.ColumnIndex == 5)
                {
                    if (GrdBill.CurrentRow.Cells["MatCode"].Value != "")
                    {
                        if (CmbGRN.Text == "With GRN" && dtcal != null)
                        {
                            var result = from tab in dtcal.AsEnumerable()
                                         where ((tab.Field<string>("ItemCode") == GrdBill.CurrentRow.Cells["MatCode"].Value))
                                         group tab by new { ItemCode = tab.Field<string>("ItemCode") }
                                             into groupDt
                                             select new
                                             {
                                                 ItemCode = groupDt.Key.ItemCode,
                                                 Rate = groupDt.Sum((r) => decimal.Parse(r["Rate"].ToString()))
                                             };
                            DataTable dt1 = new DataTable();
                            dt1.Columns.Add("ItemCode", typeof(string));
                            dt1.Columns.Add("Rate", typeof(double));
                            foreach (var item in result)
                            {
                                dt1.Rows.Add(item.ItemCode, item.Rate);
                            }
                            //GrdBill.CurrentRow.Cells["RateDiff"].Value = Convert.ToDouble(GrdBill.CurrentRow.Cells["Rs"].Value) - Convert.ToDouble(dt1.Rows[0]["Rate"].ToString());
                        }
                    }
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
            if (txtEdTaxPer.Text == "") txtEdTaxPer.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (TxtEdAmount.Text == "") TxtEdAmount.Text = "0.00";
            if (TxtSTPer.Text == "") TxtSTPer.Text = "0.00";
            if (TxtSTAmt.Text == "") TxtSTAmt.Text = "0.00";
            if (TxtGrandTot.Text == "") TxtGrandTot.Text = "0.00";
            if (txtTotalSerValue.Text == "") txtTotalSerValue.Text = "0.00";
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
            if (TxtTCSAmount.Text == "") TxtTCSAmount.Text = "0.00";
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
            if (txtTdsAdvance.Text == "") txtTdsAdvance.Text = "0.00";
            if (txttransporter.Text == "") txttransporter.Text = "0.00";
            if (txtMaterial.Text == "") txtMaterial.Text = "0.00";
            if (txtOthers.Text == "") txtOthers.Text = "0.00";
            if (TxtTdsServiceTax.Text == "") TxtTdsServiceTax.Text = "0.00";

            if (txtTaxableValue.Text == "") txtTaxableValue.Text = "0.00";
            if (txtProviderPer.Text == "") txtProviderValue.Text = "0.00";
            if (txtProviderValue.Text == "") txtTdsAdvance.Text = "0.00";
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
            if (txtProvisions.Text == "") txtProvisions.Text = "0.00";
            if (txtReimbursement.Text == "") txtReimbursement.Text = "0.00";
            if (txtCVDPer.Text == "") txtCVDPer.Text = "0.00";
            if (txtCVDAmount.Text == "") txtCVDAmount.Text = "0.00";
            if (txtAdditionalDuty.Text == "") txtAdditionalDuty.Text = "0.00";

            //chkSaleTaxEligible.Checked = true;
            //chkEdEligible.Checked = true;
            //ChkSerTaxEligible.Checked = true;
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
            txtProvisions.Text = "0.00";
            txtReimbursement.Text = "0.00";
            txtCVDPer.Text = "0.00";
            txtCVDAmount.Text = "0.00";
            txtAdditionalDuty.Text = "0.00";

        }

        private void GridCalculateNetTotal()
        {
            if (StrAction != "View")
            {
                  Digit();
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                //for (int i = 0; i < GrdBill.RowCount - 1; i++)
                //{
                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells["RateDiff"].Value) >= 0.00)
                //    {
                //        Double DisPer = Convert.ToDouble(GrdBill.Rows[i].Cells["RateDiff"].Value);
                //        Double DisAmt = DisPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value) == STCOM.STRndFormatNo(DisAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value) == 0)
                //        //{
                //        GrdBill.Rows[i].Cells["Discount"].Value = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                //        //}
                //    }

                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells["Amt"].Value) >= 0.00)
                //    {
                //        Double Edper = Convert.ToDouble(GrdBill.Rows[i].Cells["Amt"].Value);
                //        Double Ed = Edper * ((Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableRate"].Value) == STCOM.STRndFormatNo(Ed, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableRate"].Value) == 0)
                //        //{
                //        GrdBill.Rows[i].Cells["AssessableRate"].Value = STCOM.STRndFormatNo(Ed, 2).ToString();
                //        //}
                //    }
                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value) >= 0.00)
                //    {
                //        Double Cessper = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);
                //        Double CessAmt = Cessper * ((Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableRate"].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceRate"].Value) == STCOM.STRndFormatNo(CessAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceRate"].Value) == 0)
                //        //{
                //        GrdBill.Rows[i].Cells["ServiceRate"].Value = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                //        //}
                //    }

                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value) >= 0.00)
                //    {
                //        Double SHper = Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value);
                //        Double ShAmt = SHper * (Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableRate"].Value) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["LedgerCode"].Value) == STCOM.STRndFormatNo(ShAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells["LedgerCode"].Value) == 0)
                //        //{
                //        GrdBill.Rows[i].Cells["LedgerCode"].Value = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                //        //}
                //    }
                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value) >= 0.00)
                //    {
                //        Double TaxPer = Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value);
                //        Double TaxAmt = TaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableRate"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceRate"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["LedgerCode"].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value)) / 100);
                //        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTPer"].Value) == STCOM.STRndFormatNo(TaxAmt, 2) || Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTPer"].Value) == 0)
                //        //{
                //        GrdBill.Rows[i].Cells["SGSTPer"].Value = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                //        //}
                //    }

                //    if (Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTAmt"].Value) >= 0.00)
                //    {
                //        Double SerTaxPer = Convert.ToDouble(GrdBill.Rows[0].Cells[18].Value);
                //        Double SerTaxAmt = SerTaxPer * ((Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value)) / 100);
                //        GrdBill.Rows[i].Cells["IGSTPer"].Value = STCOM.STRndFormatNo(SerTaxAmt, 2).ToString();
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
                //NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(TxtDiscountAmt.Text));

                if (ChkEdIncluded.Checked == true && (CmbPurBillType.Text == "1st Stage Dealer" || CmbPurBillType.Text == "2nd Stage Dealer" || CmbPurBillType.Text == "Labour Bill"))
                {
                 //   NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtDiscountAmt.Text)));
                    NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtDiscountAmt.Text)));
                }
                
                TxtNetTot.Text = NetAmt.ToString();
                TxtRndAmt.Text = NetAmt.ToString();
                //TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                //TxtTotTax.Text = TotTax.ToString();
                //}
            }
        }

        private void CalculateNetTotal()
        {
            if (TxtOtherCharge.Text == "-")
            {
                TxtOtherCharge.Text = "-0.00";
            }
            if (TxtOtherCharge.Text == ".")
            {
                TxtOtherCharge.Text = "0.00";
            }
            Double NetAmt = 0.00, TotTax;
            if (StrAction != "View")
            {
                Digit();
                txtServiceValue.Text = txtTotalSerValue.Text;


                if (CboServiceType.Text == "FREIGHT (S.T 100% PROVIDER)" || CboServiceType.Text == "FREIGHT (S.T PAYABLE BY TRANSPORTER)" || CboServiceType.Text == "TRANSPORTATION")
                {
                    dt = BL.SelectNonAccPurDetails(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (txtServiceValue.Text != "")
                    {
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                            {
                                txtTaxablePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                                double St = Convert.ToDouble(txtServiceValue.Text) + Convert.ToDouble(TxtFreight.Text);
                                txtTaxableValue.Text = (St * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                            }
                            else
                            {
                                txtTaxablePer.Text = "0.00";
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
                    else
                    {
                        txtTaxablePer.Text = "0.00";
                        txtTaxableValue.Text = "0.00";
                        txtProviderPer.Text = "0.00";
                        txtProviderValue.Text = "0.00";
                        txtReceipientPer.Text = "0.00";
                        txtReceipientValue.Text = "0.00";
                    }
                }
                else
                {

                    dt = BL.SelectNonAccPurDetails(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                    else
                    {
                        txtTaxablePer.Text = "0.00";
                        txtTaxableValue.Text = "0.00";
                        txtProviderPer.Text = "0.00";
                        txtProviderValue.Text = "0.00";
                        txtReceipientPer.Text = "0.00";
                        txtReceipientValue.Text = "0.00";
                    }
                }

                //if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    ////////////

                    /*if (TxtDiscountPer.Text != "0.00")
                    {
                        Double DisPer = Convert.ToDouble(TxtDiscountPer.Text);
                        Double DisAmt = DisPer * ((Convert.ToDouble(TxtGrandTot.Text)) / 100);
                        TxtDiscountAmt.Text = STCOM.STRndFormatNo(DisAmt, 0).ToString();
                    }*/
                    if (TxtPackingForwardingPercent.Text != "0.00")
                    {
                        Double PFPer = Convert.ToDouble(TxtPackingForwardingPercent.Text);
                        Double PFAmt = PFPer * ((Convert.ToDouble(TxtGrandTot.Text)) / 100);
                        TxtPackingForwardingAmt.Text = STCOM.STRndFormatNo(PFAmt, 0).ToString();
                    }


                    if (txtServiceTaxPer.Text != "0.00")
                    {
                        float SerTaxper = float.Parse(txtServiceTaxPer.Text);
                        Double SerTaxAmt = 0;
                        if (CboSerTaxApplicable.Text == "YES")
                        {
                            //SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtProviderValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtProviderValue.Text)) / 100);
                        }
                        else
                        {
                            //Changed
                            //SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtServiceValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                            SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtTotalSerValue.Text)) / 100);
                        }
                        txtServiceTaxValue.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                    }
                    if (txtSerCessPer.Text != "0.00")
                    {
                        float SerCessper = float.Parse(txtSerCessPer.Text);
                        //Double SerCessAmt = SerCessper * ((Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);//((Convert.ToDouble(txtServiceTaxValue.Text)) / 100);
                        Double SerCessAmt = SerCessper * ((Convert.ToDouble(txtTotalSerValue.Text)) / 100);//((Convert.ToDouble(txtServiceTaxValue.Text)) / 100);
                        if (ChkRndServiceTax.Checked = true)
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
                        //Double SerShAmt = SerSHper * ((Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);//((Convert.ToDouble(txtServiceTaxValue.Text)) / 100);
                        Double SerShAmt = SerSHper * ((Convert.ToDouble(txtTotalSerValue.Text)) / 100);//((Convert.ToDouble(txtServiceTaxValue.Text)) / 100);
                        if (ChkRndServiceTax.Checked = true)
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
                        Double SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtTotAccValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                        if (CmbPurBillType.Text!= "1st Stage Dealer" && CmbPurBillType.Text != "2nd Stage Dealer")
                        {
                            TxtEdAmount.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                        }
                    }

                    if (TxtCessPer.Text != "0.00")
                    {
                        float Cessper = float.Parse(TxtCessPer.Text);
                        Double CessAmt = Cessper * ((Convert.ToDouble(TxtEdAmount.Text)) / 100);
                        TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 0).ToString();
                    }

                    if (TxtShCessPer.Text != "0.00")
                    {
                        float SHper = float.Parse(TxtShCessPer.Text);
                        Double ShAmt = SHper * ((Convert.ToDouble(TxtEdAmount.Text)) / 100);
                        TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 0).ToString();
                    }

                    if (TxtSTPer.Text != "0.00")
                    {
                        float TaxPer = float.Parse(TxtSTPer.Text);
                        Double TaxAmt = 0;
                        
                        if (ChkServiceValue.Checked == true)
                        {
                            TaxAmt = TaxPer * ((Convert.ToDouble(txtServiceValue.Text)) / 100);
                            if (ChkRoundTax.Checked == true)
                            {
                                TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                            }
                            else
                            {
                                TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                            }
                        }
                        else
                        {
                            if (ChkEdIncluded.Checked == true)
                            {
                                //TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + +Convert.ToDouble(TxtPackingForwardingAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                                TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + +Convert.ToDouble(TxtPackingForwardingAmt.Text)) / 100);
                            }
                            else
                            {
                                //TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) +Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                                TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) / 100);
                            }
                            if (ChkRoundTax.Checked == true)
                            {
                                TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                            }
                            else
                            {
                                TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                            }
                        }
                    }

                    string tds = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);


            
                    if ((cmbtds.Text == "YES" && (Convert.ToBoolean(GrdGRN.Rows[0].Cells[16].Value) == true) || CmbPurBillType.Text == "Labour Bill" ))
                    {
                        // txtTdsValue.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                        //txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                        txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text)  - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();

                    }




                    else  if (tds == "0.000" || CmbPurBillType.Text == "Supplier")
                      {

                   
                        txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();

           
                  
                      }

                    


                    else 
                    {
                        txtTdsValue.Text = "0.00";
                    }

                    if (CmbGRN.Text == "Without GRN")
                    {
                        if (CmbPurBillType.Text == "Expense")
                        {
                            if (cmbtds.Text == "YES")
                            {
                                txtTdsValue.Text = (Convert.ToDouble(txtTotalSerValue.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                            }
                        }
                    }
                    /*if (cmbtds.Text == "YES")
                    {
                       // txtTdsValue.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                        txtTdsValue.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtFreight.Text) - Convert.ToDouble(txtTds30kvalue.Text) - Convert.ToDouble(txtTdsAdvance.Text) - Convert.ToDouble(txttransporter.Text) - Convert.ToDouble(txtMaterial.Text) - Convert.ToDouble(txtOthers.Text) - Convert.ToDouble(txtProvisions.Text) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                    }
                    else
                    {
                        txtTdsValue.Text = "0.00";
                    }
*/
                    ////if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                    ////}
                    ////if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                    ////}
                    ////if (Convert.ToDouble(txttransporter.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txttransporter.Text)).ToString();
                    ////}
                    ////if (Convert.ToDouble(txtMaterial.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtMaterial.Text)).ToString();
                    ////}
                    ////if (Convert.ToDouble(txtOthers.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtOthers.Text)).ToString();
                    ////}
                    ////if (Convert.ToDouble(txtProvisions.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtProvisions.Text)).ToString();
                    ////}
                    ////if (Convert.ToDouble(txtReimbursement.Text) > 0)
                    ////{
                    ////    txtTdsValue.Text = (((Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text)) - Convert.ToDouble(TxtDiscountAmt.Text)) - Convert.ToDouble(txtReimbursement.Text)).ToString();
                    ////}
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
                            TxtTDSAmt.Text = (Math.Ceiling(((Convert.ToDouble(txtTdsValue.Text) - (Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text))) * Convert.ToDouble(TxtTDSPer.Text) / 100))).ToString();
                        }
                        else
                        {
                            TxtTdsServiceTax.Text = "0.00";
                            TxtTDSAmt.Text = (Math.Ceiling(((Convert.ToDouble(txtTdsValue.Text)) * Convert.ToDouble(TxtTDSPer.Text) / 100))).ToString();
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

                    //changed
                   // TxtGrandTot.Text = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(txtTotalSerValue.Text)).ToString("0.00");
                   
                    if (ChkEdIncluded.Checked == true)
                    {
                        //NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) - Convert.ToDouble(TxtDiscountAmt.Text);
                        //NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) - Convert.ToDouble(TxtTDSAmt.Text);
                    }
                    else
                    {
                        //NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) - Convert.ToDouble(TxtDiscountAmt.Text);
                        //NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtTotTax.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) - Convert.ToDouble(TxtTDSAmt.Text);
                    }
                    TxtNetTot.Text = NetAmt.ToString();
                    txttcsnettotal.Text = NetAmt.ToString();
                    Double TCSLimit1, TCSAmount = 0.00;
                    //TxtTCSAmount.Text = "0.00";
                    //TxtTCSAmount.Text = "0.00";
                   
                        if (Convert.ToString(TxtTCSPer.Text) != "0.00")
                        {
                            String S = SW.SWGet_Name("CmbTCSType", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                            String S1 = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                            String S2 = SW.SWGet_Name("TCSLimit", "Tbl_VendorHd", "PartyCode", TxtPartyCode.Text);
                            Double tcslimit1 = 0;
                            if (S2 != "")
                            {
                                tcslimit1 = Convert.ToDouble(S2);
                            }
                            else
                            {
                                tcslimit1 = 0;
                            }
                            if (Convert.ToString(S) == "Yes" && tcslimit1 > 0)
                            {
                                if (TxtTCSPer.Text != "")
                                {
                                    DataTable TCSLimit = new DataTable();
                                    TCSLimit = BL.SelectSupplierMaster(TxtPartyCode.Text, "PurchasebillGST", SW.AccountYear(), "", "");
                                    Double TcsPer = Convert.ToDouble(TxtTCSPer.Text);
                                    double OverallSubTotal = Convert.ToDouble(TCSLimit.Rows[0]["TCSLimit"]);
                                    double CurrentSubTotal = Convert.ToDouble(TxtNetTot.Text);
                                    Double TCS = OverallSubTotal + CurrentSubTotal;
                                    if (TCS >= tcslimit1)
                                    {

                                        TCSLimit1 = Convert.ToDouble(TxtNetTot.Text);
                                        TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                                        TxtTCSAmount.Text = STCOM.STRndFormatNo(TCSAmount, 2).ToString();

                                        //GrdTaxDetails.Rows.Add();
                                        //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                                        //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SW.SWGet_Name("TaxCode", "tbl_taxmaster", "TaxGroupName", "TCS");
                                        //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxGroupName", "TCS");
                                        //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();
                                    }
                                    else
                                    {

                                        TxtTCSAmount.Text = "0.00";

                                    }
                                }
                            }
                            else if (Convert.ToString(S) == "Yes")
                            {
                                TxtTCSPer.Text = S1;
                                //TxtTCSPer.Text = "0.100";
                                Double TcsPer = Convert.ToDouble(TxtTCSPer.Text);
                                TCSLimit1 = Convert.ToDouble(TxtNetTot.Text);
                                TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                                //(TCSAmount).ToString();
                                TxtTCSAmount.Text = STCOM.STRndFormatNo(TCSAmount, 2).ToString();
                                //GrdTaxDetails.Rows.Add();
                                //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                                //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SW.SWGet_Name("TaxCode", "tbl_taxmaster", "TaxGroupName", "TCS");
                                //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxGroupName", "TCS");
                                //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();

                            }
                            else if (Convert.ToString(S) == "No")
                            {
                                TxtTCSAmount.Text = "0.00";
                            }
                            else
                            {
                                TxtTCSAmount.Text = "0.00";
                            }
                        }
                   

                    //Double tcsamount1 = Convert.ToDouble(TxtTCSAmount.Text);
                    //Double tcsamountt1 = Convert.ToDouble(NetAmt - tcsamount1);
                    //txttcsnettotal.Text = Convert.ToString(tcsamountt1);
                    // txttcsnettotal.Text = Convert.ToString(NetAmt - Convert.ToDouble(TxtTCSAmount.Text));
                    TotTax = (Convert.ToDouble(TxtTotTax.Text));//(Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                    //TxtTotTax.Text = TotTax.ToString();
                    Double Netfinal = Convert.ToDouble(TxtNetTot.Text);
                    Double tcsamountfinal = Convert.ToDouble(TxtTCSAmount.Text);
                    Double Nettotalfinal = (Netfinal + tcsamountfinal);
                    TxtNetTot.Text = STCOM.STRndFormatNo(Nettotalfinal, 2).ToString();
                    //TxtNetTot.Text = NetAmt.ToString();
                    //Double tcsamount1 = Convert.ToDouble(TxtTCSAmount.Text);
                    //Double tcsamountt1 = Convert.ToDouble(NetAmt - tcsamount1);
                    //txttcsnettotal.Text = Convert.ToString(tcsamountt1);
                    //TotTax = (Convert.ToDouble(TxtTotTax.Text));//(Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                    //TxtTotTax.Text = TotTax.ToString();

                    Double netamountfinal = Convert.ToDouble(TxtNetTot.Text);
                    if (ChkRndAmt.Checked == true)
                    {
                        TxtRndAmt.Text = STCOM.STRndFormatNo(netamountfinal, 0).ToString();
                        //sharmi
                        Double BillBookingAmount = 0;
                         BillBookingAmount= (Convert.ToDouble(TxtRndAmt.Text) + Convert.ToDouble( TxtTDSAmt.Text));
                         TxtBillBookingAmount.Text = BillBookingAmount.ToString();
                         TxtBillAmt.Text = BillBookingAmount.ToString();

                    }
                    else
                    {
                        TxtRndAmt.Text = netamountfinal.ToString();
                        Double BillBookingAmount = 0;
                        BillBookingAmount = (Convert.ToDouble(TxtRndAmt.Text) + Convert.ToDouble(TxtTDSAmt.Text));
                        TxtBillBookingAmount.Text = BillBookingAmount.ToString();
                        TxtBillAmt.Text = BillBookingAmount.ToString();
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
        int intLabour = 0;
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            AService = 0.00;
            AService1 = 0.00;
            AService2 = 0.00;
            AService3 = 0.00;
            try
            {
                if (CmbGRN.SelectedIndex < 0)
                {
                    MessageBox.Show("select GRN Type");
                }

              
                else
                {
                    dt = BL.SelectNonAccPurDetails("", "BtnProcess", "", "", "", "", "", "", "", "");
                    DataTable dtp = new DataTable();
                    DataTable dtp1 = new DataTable();
                    DataRow Ver = null;
                    dtp.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                    dtp.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    dtp.Columns.Add(new DataColumn("AdvQty", typeof(string)));
                    dtp.Columns.Add(new DataColumn("BilledQty", typeof(string)));
                    dtp.Columns.Add(new DataColumn("RecQty", typeof(string)));
                    dtp.Columns.Add(new DataColumn("ShortQty", typeof(string)));
                    dtp.Columns.Add(new DataColumn("Rate", typeof(string)));
                    dtp.Columns.Add(new DataColumn("GRNNo", typeof(string)));
                    dtp.Columns.Add(new DataColumn("PONo", typeof(string)));
                    dtp.Columns.Add(new DataColumn("RejectedQty", typeof(string)));
                    dtp.Columns.Add(new DataColumn("Labour", typeof(int)));

                    for (int i = 0; i < GrdGRN.Rows.Count - 1; i++)
                    {
                        if (Convert.ToInt16(GrdGRN.Rows[i].Cells["Select"].Value) == 1)
                        {
                            Ver = dtp.NewRow();
                            Ver["VoucherNo"] = Convert.ToString(TxtVoucherNo.Text + "/" + TxtAccountYear.Text);
                            Ver["ItemCode"] = Convert.ToString(GrdGRN.Rows[i].Cells["MaterialCode"].Value);
                            Ver["AdvQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["AdvisedQty"].Value);
                            Ver["RecQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value);
                            if (Convert.ToDouble(GrdGRN.Rows[i].Cells["ShortageQty"].Value) < 0)
                            {
                                Ver["ShortQty"] = 0.00;
                            }
                            else
                            {
                                Ver["ShortQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["ShortageQty"].Value);
                            }
                            Ver["Rate"] = Convert.ToString(GrdGRN.Rows[i].Cells["Rate"].Value);
                           
                            Ver["GRNNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["GRNNo"].Value);
                            Ver["PONo"] = Convert.ToString(GrdGRN.Rows[i].Cells["PONo"].Value);
                            Ver["RejectedQty"] = Convert.ToString(GrdGRN.Rows[i].Cells["RejQty"].Value);
                            Ver["Labour"] = Convert.ToInt32(GrdGRN.Rows[i].Cells["Labour"].Value);
                            if (Convert.ToDouble(GrdGRN.Rows[i].Cells["ShortageQty"].Value) != 0)
                            {
                                if (Convert.ToDouble(GrdGRN.Rows[i].Cells["AdvisedQty"].Value) < Convert.ToDouble(GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value))
                                {
                                    AService = Convert.ToDouble(Convert.ToDouble(GrdGRN.Rows[i].Cells["AdvisedQty"].Value) * Convert.ToDouble(GrdGRN.Rows[i].Cells["Rate"].Value));
                                }
                                else
                                {
                                    AService = Convert.ToDouble(Convert.ToDouble(GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value) * Convert.ToDouble(GrdGRN.Rows[i].Cells["Rate"].Value));
                                }
                                AService1 = AService1 + AService;
                            }
                            else
                            {
                                if (Convert.ToDouble(GrdGRN.Rows[i].Cells["AdvisedQty"].Value) < Convert.ToDouble(GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value))
                                {
                                    AService = Convert.ToDouble(Convert.ToDouble(GrdGRN.Rows[i].Cells["AdvisedQty"].Value) * Convert.ToDouble(GrdGRN.Rows[i].Cells["Rate"].Value));
                                }
                                else
                                {
                                    AService = Convert.ToDouble(Convert.ToDouble(GrdGRN.Rows[i].Cells["ReceivedQuantity"].Value) * Convert.ToDouble(GrdGRN.Rows[i].Cells["Rate"].Value));
                                }
                                AService2 = AService2 + AService;
                            }
                            AService3 = AService1 + AService2;
                           
                            dtp.Rows.Add(Ver);
                            dtp1 = dtp;

                            //dtp = BL.PurchBillIns(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, Convert.ToString(GrdGRN.Rows[i].Cells["MaterialCode"].Value), Convert.ToString(GrdGRN.Rows[i].Cells["AdvisedQty"].Value),
                            //    Convert.ToString(GrdGRN.Rows[i].Cells["ShortageQty"].Value), Convert.ToInt16(i + 1), Convert.ToString(GrdGRN.Rows[i].Cells["GRNNo"].Value));
                        }
                    }
                    BL.PurchBillIns(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "","","", 1, "", dtp1);
                    dtcal = new DataTable();
                    dtcal = BL.SelectMatCalc();
                    string maingroup1 = "", maingroup2 = "";
                    if (dtcal.Rows.Count > 0)
                    {
                        GrdBill.Rows.Clear();
                        double dblTotalAmt = 0;
                       
                        for (int i = 0; i < dtcal.Rows.Count; i++)
                        {
                            GrdBill.Rows.Add();
                            //if (i == 0)
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(dtcal.Rows[i]["Labour"])))
                                {
                                    if (Convert.ToDouble(dtcal.Rows[i]["Labour"].ToString()) > 0)
                                    {
                                        intLabour = 1;
                                    }
                                    else
                                    {
                                        intLabour = 0;
                                    }
                                }
                            }
                            if (maingroup1 == "")
                            {
                                maingroup1 = dtcal.Rows[i]["ItemCode"].ToString().Substring(0, 2);
                            }
                            if (maingroup1 != dtcal.Rows[i]["ItemCode"].ToString().Substring(0, 2))
                            {
                                if (maingroup2 == "")
                                {
                                    maingroup2 = dtcal.Rows[i]["ItemCode"].ToString().Substring(0, 2);
                                }
                            }
                            GrdBill.Rows[i].Cells["MatCode"].Value = dtcal.Rows[i]["ItemCode"].ToString();
                            GrdBill.Rows[i].Cells["MatName"].Value = dtcal.Rows[i]["ItemName"].ToString();
                          
                        
                                GrdBill.Rows[i].Cells["AdQty"].Value = dtcal.Rows[i]["AdvQty"].ToString();
                                  GrdBill.Rows[i].Cells["RecQty"].Value = dtcal.Rows[i]["RecQty"].ToString();
                            GrdBill.Rows[i].Cells["ShortQty"].Value = dtcal.Rows[i]["ShortQty"].ToString();
                            GrdBill.Rows[i].Cells["Rs"].Value = dtcal.Rows[i]["Rate"].ToString(); 

                            GrdBill.Rows[i].Cells["RateDiff"].Value = "0.00";
                            GrdBill.Rows[i].Cells["Discount"].Value = "0.00";
                            GrdBill.Rows[i].Cells["RejeQty"].Value = dtcal.Rows[i]["RejectedQty"].ToString();
                            GrdBill.Rows[i].Cells["Amt"].Value = Convert.ToDouble(dtcal.Rows[i]["RecQty"].ToString()) * Convert.ToDouble(dtcal.Rows[i]["Rate"].ToString());
                            if (intLabour == 0)
                            {
                                GrdBill.Rows[i].Cells["AssessableRate"].Value = dtcal.Rows[i]["Rate"].ToString();
                            }
                            else
                            {
                                GrdBill.Rows[i].Cells["AssessableRate"].Value = "0.00";
                            }
                            if (intLabour == 1)
                            {
                                GrdBill.Rows[i].Cells["ServiceRate"].Value = dtcal.Rows[i]["Rate"].ToString();
                                GrdBill.Rows[i].Cells["AssessableRate"].Value = dtcal.Rows[i]["Rate"].ToString();
                                //GrdBill.Rows[i].Cells["Rs"].Value = "0.00";
                            }
                            else
                            {
                                GrdBill.Rows[i].Cells["ServiceRate"].Value = "0.00";
                            }
                            dblTotalAmt = dblTotalAmt + Convert.ToDouble(dtcal.Rows[i]["RecQty"].ToString()) * Convert.ToDouble(dtcal.Rows[i]["Rate"].ToString());
                            GrdBill.Rows[i].Cells["AssessableRate"].ReadOnly = true;
                            GrdBill.Rows[i].Cells["GSTpercentage"].ReadOnly = false;
                            GrdBill.Rows[i].Cells["LedgerCode"].Value = SW.SWGet_Name("AccountLedger", "Tbl_ItemHd", "Itemcode", dtcal.Rows[i]["ItemCode"].ToString());
                        }

                        
                        //if (intLabour == 0)
                        //{
                        //    string strMainCode = "";
                        //    string strSubCode = "";
                        //    strMainCode = SW.SWGet_Name("MainGroup", "ViwAccountItemDetails", "ItemCode", dtcal.Rows[0]["ItemCode"].ToString());
                        //    strSubCode = SW.SWGet_Name("SubGroup", "ViwAccountItemDetails", "ItemCode", dtcal.Rows[0]["ItemCode"].ToString());
                        //    string strAccCode = "";
                        //    string strAccName = "";
                        //    if (strMainCode == "FG")
                        //    {
                        //        strAccCode = SW.SWGet_NameThree("AccCode", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE ACCOUNT");
                        //        strAccName = SW.SWGet_NameThree("AccName", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE ACCOUNT");
                        //    }
                        //    else
                        //    {
                        //        strAccCode = SW.SWGet_NameTwo("AccCode", "tbl_account", "MainGroupCode", strMainCode, "Acchead", "PURCHASE ACCOUNT");
                        //        strAccName = SW.SWGet_NameTwo("AccName", "tbl_account", "MainGroupCode", strMainCode, "Acchead", "PURCHASE ACCOUNT");
                        //    }
                        //    GrdAccount.Rows.Clear();
                        //    if (strAccCode != "")
                        //    {
                        //        GrdAccount.Rows.Add();
                        //        GrdAccount.Rows[0].Cells[0].Value = "BY";
                        //        GrdAccount.Rows[0].Cells[1].Value = strAccCode;
                        //        GrdAccount.Rows[0].Cells[2].Value = strAccName;
                        //        GrdAccount.Rows[0].Cells[3].Value = dblTotalAmt;
                        //        GrdAccount.Rows[0].Cells[4].Value = "0.00";
                        //    }
                        //}
                        //else
                        //{
                        //    GrdAccount.Rows.Clear();
                        //    GrdAccount.Rows.Add();
                        //    GrdAccount.Rows[0].Cells[0].Value = "BY";
                        //    GrdAccount.Rows[0].Cells[1].Value = "A00654";
                        //    GrdAccount.Rows[0].Cells[2].Value = "LABOUR CHARGES";
                        //    GrdAccount.Rows[0].Cells[3].Value = dblTotalAmt;
                        //    GrdAccount.Rows[0].Cells[4].Value = "0.00";
                        //}

                      

                        //if (maingroup1 != maingroup2 && maingroup1 != "" && maingroup2 != "")
                        //{
                        //    MessageBox.Show("The following items has multiple main group.so,correct the BY/TO Account code.", SW.strCompanyName);
                        //}
                       
                    }
                }
                GridCalculate();
                SubTotal();
                CallAccountDetails();
                GrdBill.Focus();
                MessageBox.Show("Process Completed", SW.strCompanyName);
                TbInner.SelectedTab = TbMaterial;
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
                    TxtNetTot.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                }
                else
                {
                    TxtRndAmt.Text = NetAmt.ToString();
                    TxtNetTot.Text = NetAmt.ToString();
                }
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
                    TxtTotTax.Text = TaxTot.ToString();
                }
                else
                {
                    TaxTot = Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text);
                    TaxAmt = Convert.ToDouble(TxtTotTax.Text);
                    TxtTotTax.Text = TaxTot.ToString();
                }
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
                if (CmbPurBillType.Text == "Dealer")
                {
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
            Double _GridAmount, GrdEdAmt,_GridpackfrwdAmt,Gridfreight;
            Double _Qty, _AdQty, _Rate = 0, _Amount = 0, _TotAmt, TotAccessableAmt, TotPackFrwdAmt = 0, TotGridFreight = 0, TotSerAmt, AccessableRate, 
                SerRate, AccessableAmt,   AccessableAmtnew,
                TotSerTaxAmt, _RateDiff, Discount_Per, Discount_Amount, Discount_Amount1, Discount_AmountSer, TotSerAmtDisAmount, _Rate1,TotalQty = 0;
            _TotAmt = 0; TotAccessableAmt = 0; TotSerAmt = 0; GrdEdAmt = 0; _RateDiff = 0; Discount_Per = 0; Discount_Amount = 0; Discount_AmountSer = 0; TotSerAmtDisAmount = 0; AccessableAmtnew = 0;
            Discount_Amount1 = 0; _Rate1 = 0;
            TotSerTaxAmt = 0; 
            Double DisPer = 0, EdPer = 0, CessPer = 0, ShPer = 0, TaxPer = 0;
            String VatType = "";
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                //GrdBill.Rows[i].Cells["ShortQty"].Value = Convert.ToDouble(GrdBill.Rows[i].Cells["AdQty"].Value) - Convert.ToDouble(GrdBill.Rows[i].Cells["RecQty"].Value);



                //_Qty = Convert.ToDouble(GrdBill.Rows[i].Cells["AdQty"].Value);
                _AdQty = Convert.ToDouble(GrdBill.Rows[i].Cells["AdQty"].Value);
                _Qty = Convert.ToDouble(GrdBill.Rows[i].Cells["RecQty"].Value);
                //if (Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) != 0)
                //{
                //    _Rate1 = Convert.ToDouble(GrdBill.Rows[i].Cells["Rs"].Value);
                //}
                //else
                //{
                    _Rate = Convert.ToDouble(GrdBill.Rows[i].Cells["Rs"].Value);
                //}
                _RateDiff = Convert.ToDouble(GrdBill.Rows[i].Cells["RateDiff"].Value);
                //if (Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) != 0)
                //{
                _Amount = Convert.ToDouble(_Qty * (_Rate + _RateDiff));
                //}
                //else
                //{
                //    _Amount = Convert.ToDouble(_Qty * (_Rate + _RateDiff));
                //}
               

                //////DISCOUNT CALCULATION////

                Discount_Per = Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value);
                Discount_Amount = SW.STRndFormatNo(Discount_Per * (_Amount / 100.00), 2);
               
                GrdBill.Rows[i].Cells["Amt"].Value = Convert.ToDouble(_Amount - Discount_Amount);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells["Amt"].Value);
                _TotAmt = _TotAmt + _GridAmount;
                _GridpackfrwdAmt = Convert.ToDouble(GrdBill.Rows[i].Cells["PackingForwarding"].Value);
                TotPackFrwdAmt = TotPackFrwdAmt + _GridpackfrwdAmt;
                Gridfreight = Convert.ToDouble(GrdBill.Rows[i].Cells["Freight"].Value);
                TotGridFreight = TotGridFreight + Gridfreight;


                AccessableRate = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableRate"].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells["RateDiff"].Value);
                
                //GrdBill.Rows[i].Cells["AssessableValue"].Value = Convert.ToDouble(_Qty * AccessableRate);

                AccessableAmtnew = Convert.ToDouble(_Qty * AccessableRate);
                Discount_Per = Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value);
                Discount_Amount = SW.STRndFormatNo(Discount_Per * (AccessableAmtnew / 100.00), 2);
                //GrdBill.Rows[i].Cells["AssessableValue"].Value = Convert.ToDouble(_Qty * AccessableRate);
                GrdBill.Rows[i].Cells["AssessableValue"].Value = Convert.ToDouble(AccessableAmtnew - Discount_Amount);

                if (CmbGRN.Text == "Without GRN")
                {
                    if (CmbPurBillType.Text == "Labour Bill" || CmbPurBillType.Text == "Expense")
                    {
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) != 0)
                        //{
                        //    GrdBill.Rows[i].Cells["ServiceRate"].Value = (_Rate1);
                        //}
                        //else
                        //{
                        GrdBill.Rows[i].Cells["ServiceRate"].Value = (_Rate);
                        //}
                        //GrdBill.Rows[i].Cells["Rs"].Value = "0.00";
                    }
                    else
                    {
                        GrdBill.Rows[i].Cells["ServiceRate"].Value = "0.00";
                    }
                }
                else
                {
                    GrdBill.Rows[i].Cells["ServiceRate"].Value = (_Rate);
                }
                
                //SerRate= Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceRate"].Value);
              
                //else
                //{
                    SerRate = Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceRate"].Value);
                //}
                
                //GrdBill.Rows[i].Cells["ServiceValue"].Value = Convert.ToDouble(_Qty * SerRate);
                if (Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) == 0)
                {
                    if (Convert.ToDouble(GrdBill.Rows[i].Cells["AdQty"].Value) < Convert.ToDouble(GrdBill.Rows[i].Cells["RecQty"].Value))
                    {
                        GrdBill.Rows[i].Cells["ServiceValue"].Value = Convert.ToDouble(_AdQty * SerRate);
                    }
                    else
                    {
                        GrdBill.Rows[i].Cells["ServiceValue"].Value = Convert.ToDouble(_Qty * SerRate);
                    }
                }

                AccessableAmt = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);


                TotSerAmtDisAmount = Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value);
               

                Discount_Per = Convert.ToDouble(GrdBill.Rows[i].Cells["Discount"].Value);
                Discount_AmountSer = SW.STRndFormatNo(Discount_Per * (TotSerAmtDisAmount / 100.00), 2);
                Discount_Amount1 = Discount_Amount1 + Discount_AmountSer;
                TotAccessableAmt = TotAccessableAmt + AccessableAmt;

               if (StrAction == "Save")
                {
                    if (CmbGRN.Text == "With GRN")
                    {
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) != 0)
                        //{
                        TotSerAmt = AService3;// TotSerAmt + (SerRate * AService1);
                        //}
                        //else
                        //{
                        //    TotSerAmt = TotSerAmt + Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value);
                        //}
                    }
                    else
                    {
                        TotSerAmt = TotSerAmt + Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value);

                    }
                }
                else
                {
                    if (CmbGRN.Text == "With GRN")
                    {
                        //if (Convert.ToDouble(GrdBill.Rows[i].Cells["ShortQty"].Value) != 0)
                        //{
                        //    TotSerAmt = TotSerAmt+(SerRate * AService1);
                        //}
                        //else
                        //{
                        //    TotSerAmt = TotSerAmt + Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value);
                        //}
                        TotSerAmt = AService3;
                    }
                    else
                    {
                        TotSerAmt = TotSerAmt + Convert.ToDouble(GrdBill.Rows[i].Cells["ServiceValue"].Value);
                    }
                }
                TotalQty = TotalQty + Convert.ToDouble(GrdBill.Rows[i].Cells["AdQty"].Value);
                
            
               

          
               // TotalQty = TotalQty + Convert.ToDouble(GrdBill.Rows[i].Cells["AdQty"].Value);
                
            }
          // query example = "id = 10"
            TotSerTaxAmt = TotSerAmt;
            //TotSerTaxAmt = GrdEdAmt;
            //TxtDiscountPer.Text = DisPer.ToString();
            //txtEdTaxPer.Text = EdPer.ToString();
            //TxtCessPer.Text = CessPer.ToString();
            //TxtShCessPer.Text = ShPer.ToString();
            //TxtSTPer.Text = TaxPer.ToString();
            //CmbSTType.Text = VatType.ToString();

            txtTotAccValue.Text = TotAccessableAmt.ToString();
            //txtTotalSerValue.Text = Convert.ToDouble(_TotAmt).ToString();
            txtTotalSerValue.Text =Convert.ToString(TotSerAmt-Discount_Amount1);

            
            TxtGrandTot.Text = _TotAmt.ToString();
            TxtNetTot.Text = _TotAmt.ToString();// (_TotAmt + TotSerAmt).ToString();
            TxtTotalQty.Text = TotalQty.ToString();
            TxtPackingForwardingAmt.Text = Convert.ToString(TotPackFrwdAmt);
            TxtFreight.Text = Convert.ToString(TotGridFreight);
            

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
            GridCalculateNetTotal();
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
                    dt1 = BL.SelectExpenseJournal(TxtTDSPer.Text, "DiffrentPercentage", MdlAuto.StrAccYear, "", "", "");
                    if (dt1.Rows.Count > 0)
                    {
                        //TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                        TxtTDSAccCode.Text = dt1.Rows[0]["Account"].ToString();
                        TxtTDSAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                    }
                    else
                    {
                         TxtTDSAccCode.Text ="";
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
                if (CmbGRN.Text == "With GRN")
                {
                    GrdBill.ReadOnly = false; 
                    TxtDueDays.Enabled = true;
                    //if (GrdBill.Rows.Count > 0)
                    //{
                        GrdBill.Columns[6].ReadOnly = true;
                    //}
                    TbInner.SelectedTab = TbGRN;
                   
                }
                else
                {

                    GrdBill.ReadOnly = false;
                    TbInner.SelectedTab = TbMaterial;
                    TxtDueDays.Enabled = false;
                    GrdBill.Columns[6].ReadOnly = false;
                               // GrdBill.CurrentRow.Cells[3].ReadOnly = true;
                
                }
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
            
        }

        private void TxtBillDate_Leave(object sender, EventArgs e)
        {
            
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
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBill");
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
                SW.SWNumericMinus(Convert.ToString(TxtOtherCharge.Text), e);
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
                if (Data != "1")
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
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                            }
                        }
                        if (GrdBill.CurrentCell.ColumnIndex == 17)
                        {
                            Callsearch("GSTTax");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                RndAmt = Convert.ToDouble(TxtBillBookingAmount.Text);
                ///sharmi
                //BillAmt = Convert.ToDouble(TxtBillAmt.Text);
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
                        GridCalculate();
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
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                        //DisplayDtSupplier(TxtPartyCode.Text);
                    }
                }
                else
                {
                    if (txtCodeGen.Text!="" && TxtVoucherNo.Text !="")
                    {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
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

                if (GrdGRN.CurrentCell.ColumnIndex == 13)
                {

                    GrdGRN.Columns[13].ReadOnly = true;
                }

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
                if (CmbPurBillType.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectNonAccPurDetails("", "BillTypeNo", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, TxtPartyCode.Text, CmbPurBillType.Text, "", "");
                    if (dt.Rows.Count > 0)
                    {
                        TxtBillTypeNo.Text = Convert.ToString(dt.Rows[0]["TypeNo"]);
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
                    DiffAmt = Convert.ToDouble(TxtBillBookingAmount.Text);
                   // sharmi
                    //BillAmt = Convert.ToDouble(TxtBillAmt.Text);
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
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - 
                            Convert.ToDouble(TxtDiscountAmt.Text) - 
                            Convert.ToDouble(TxtTDSAmt.Text);
                        TxtNetTot.Text = NetAmt.ToString();
                    }
                    else if (CmbPurBillType.Text == "1st Stage Dealer")
                    {
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text) + Convert.ToDouble(TxtOcAmt.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        TxtNetTot.Text = NetAmt.ToString();
                    }
                    else if (CmbPurBillType.Text == "2nd Stage Dealer")
                    {
                        NetAmt = (Convert.ToDouble(TxtGrandTot.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSCAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtOtherCharge.Text)) - Convert.ToDouble(TxtDiscountAmt.Text) - Convert.ToDouble(TxtTDSAmt.Text);
                        TxtNetTot.Text = NetAmt.ToString();
                    }

                    TxtNetTot.Text = NetAmt.ToString();
                    TotTax = (Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtShCessAmt.Text));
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
                        TxtTotTax.Text = TxtTotTax.Text;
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

        private void FrmPurchesBillEntry_Load(object sender, EventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
                
                //FillGrid("Load");
                TxtPartyName.Focus();
                if(StrAction == "Save")
                {
                    DTP1.Enabled = true;
                }
                
                TxtPartyCode.Enabled = true;
                PnlCostCenter.Visible = false;
                TxtLocationCode.Focus();
                chkSaleTaxEligible.Checked = false;
                chkEdEligible.Checked = false;
                ChkSerTaxEligible.Checked = false;
                Combolist();
                 
                Digit();

                CboServiceType.Items.Clear();
                dt = BL.SelectNonAccPurDetails("", "ServiceTax", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    CboServiceType.Items.Add("");
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        CboServiceType.Items.Add(dt.Rows[i][0].ToString());
                    }
                }
                if (Data != "1")
                {
                    GrdAccount.Rows[0].Cells[0].Value = "BY";
                    DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                    DtData4.Columns.Add(new DataColumn("AccCode", typeof(string)));
                    DtData4.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                    DtData4.Columns.Add(new DataColumn("CostCentreCode", typeof(string)));
                    DtData4.Columns.Add(new DataColumn("CostCentreName", typeof(string)));
                    DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
                    DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));
                    DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));

                    DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));


                    DtAccountDetGST.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                    DtAccountDetGST.Columns.Add(new DataColumn("AccountNAme", typeof(string)));
                    DtAccountDetGST.Columns.Add(new DataColumn("Credit", typeof(string)));
                    DtAccountDetGST.Columns.Add(new DataColumn("Debit", typeof(double)));
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");

                    //  GrdAccount.Rows[0].Cells[0].Value = "BY";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                    if (StrAction == "Save")
                    {
                        CodeGen();
                    }
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    CmbGRN.Text = "With GRN";
                    BtnPending.Enabled = false;
                    //GrdBill.CurrentRow.Cells[6].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Combolist()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectNonAccPurDetails("", "BillType", "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                NBillType.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    NBillType.Items.Add(dt.Rows[i]["BillTypeName"].ToString());
                }
            }
        }

        private void FrmPurchesBillEntry_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPurchesBillEntry_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
            
                //if (e.CloseReason == CloseReason.TaskManagerClosing)
                //{
                //    SqlConnection con = SW.SwotConnection();
                //    con.Open();
                //    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                //    SqlDataReader TheReader = cmd.ExecuteReader();
                //    TheReader.Close();
                //    con.Close();
                //    Environment.Exit(0);
                //}
                //e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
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
            //SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
            //BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
            if (MdlAuto.StrAdd == "0")
            {
                BtnSubmit.Enabled = false;
            }
            else
            {
                BtnSubmit.Enabled = true;
            }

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
                    if (TxtVoucherNo.Text == "")
                    {
                        MessageBox.Show("Voucher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtVoucherNo.Focus();
                    }
                    else
                    {
                        if (CmbGRN.Text == "With GRN")
                        {
                            GrdGRN.Tag = "OSOOOOSSOOOOOOOOOOOOOOOOOOO";
                            CmbStatus.Text = "Pending";
                        }
                        else if (CmbGRN.Text == "Without GRN")
                        {
                            GrdGRN.Tag = "OOOOOOOOOOOOOOOOOOOOOOOOOOO";
                            CmbStatus.Text = "Pending";
                        }

                        //for (int i = 0; i < GrdGRN.RowCount - 1; i++)
                        //{
                        //    if (Convert.ToString(GrdGRN.Rows[i].Cells["Select"].Value) == "True")
                        //    {
                        //        if (GrdGRN.Rows[i].Cells["DCBillNo"].Value.ToString() == "" || GrdGRN.Rows[i].Cells["DCBillNo"].Value.ToString()=="null")
                        //        {
                        //            MessageBox.Show("DCNo should not be empty in Row No:" + (i + 1), SW.strCompanyName);
                        //            return;
                        //        }
                        //    }
                        //}
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdGRN))
                            {
                                if (SW.SWGridValidate(GrdBill))
                                {
                                    if (SW.SWGridValidate(GrdAccount))
                                    {
                                        if (SW.ChkRepeatData("Tbl_PurchaseBillHd", "VoucherNo", TxtVoucherNo.Text + "/" + TxtAccountYear.Text))
                                        {
                                            if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                            if (TxtTotalCredit.Text == "") TxtTotalCredit.Text = "0.00";
                                            if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                            {
                                                MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                                return;
                                            }
                                            //if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "CheckSelect", "1", "Bank Payments"))
                                            {
                                              //  if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "CheckSelect", "1", "Cash Payments"))
                                                {
                                                //    if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "CheckSelect", "1", "Bank Receipts"))
                                                    {
                                                  //      if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "CheckSelect", "1", "Cash Receipts"))
                                                        {
                                                    //        if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", TxtVoucherNo.Text + "/" + TxtAccountYear.Text, "", "", "DebitNote"))
                                                            {
                                                                //if (ChkInnerCostCenterDetails() == false)
                                                                //{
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
                        GrdGRN.Tag = "OSOOOOSSOOOOOOOOOOOOOOOOOOO";
                        CmbStatus.Text = "Pending";
                    }
                    else if (CmbGRN.Text == "Without GRN")
                    {
                        GrdGRN.Tag = "OOOOOOOOOOOOOOOOOOOOOOOOOOO";
                        if (CmbStatus.Visible == false)
                        {
                            if (CmbStatus.Text == "Not Approved")
                            {
                                CmbStatus.Text = "Pending";
                            }
                        }
                    }
                    if (TxtVoucherNo.Text != "")
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdGRN))
                            {
                                if (SW.SWGridValidate(GrdBill))
                                {
                                    
                                    if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                    if (TxtTotalCredit.Text == "") TxtTotalCredit.Text = "0.00";
                                    if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                    {
                                        MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                        return;
                                    }
                                    if (ChkInnerCostCenterDetails() == false)
                                    {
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
                                                if (PDebitTotal != Convert.ToDouble(TxtNetTot.Text))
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

        private bool ChkInnerCostCenterDetails()
        {
            bool ChkQty = true;
            string AccCode, Status;
            for (int i = 0; i < GrdAccount.Rows.Count - 1; i++)
            {

                AccCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);


                Status = "";
                Status = Convert.ToString(SW.SWGet_NameTwo("CostCentreApplicable", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                if (Status == "YES")
                {

                    ChkQty = false;

                    int intCount = DtData4.Rows.Count;

                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtData4.Rows[intCount - 1][1].ToString() == AccCode)// GrdCashPayment.CurrentRow.Cells[1].Value.ToString())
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
            SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    GrdService.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    GrdTaxDetails.Rows.Count = 1;
                    DtData4.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //DTP1.Enabled = true;
                    TxtPartyCode.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                    CodeGen();
                    TxtLocationCode.Focus();
                    CmbGRN.Text = "With GRN";
                    BtnPending.Enabled = false;
                    NBillType.SelectedIndex = -1;
                    Combolist();
                    AService = 0.00;
                    AService1 = 0.00;
                }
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
                CmbSGRNType.SelectedIndex = -1;
                TxtSGRNNo.Clear();
                TxtSBillNo.Clear();
                EnterLeave();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid("");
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
                if (Load != "Load")
                {
                    //GrdPurchaseBill.Rows.Clear();
                    dt = BL.SelectNonAccPurDetails("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {

                        GrdPurchaseBill.AutoGenerateColumns = false;
                        GrdPurchaseBill.DataSource = dt;
                        SW.SWRowHeaderNo(GrdPurchaseBill);
                    }
                    else
                    {
                        GrdPurchaseBill.AutoGenerateColumns = false;
                        GrdPurchaseBill.DataSource = dt;
                        GrdPurchaseBill.Refresh();
                    }

                       /* for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdPurchaseBill.Rows.Add();
                            GrdPurchaseBill.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdPurchaseBill.Rows[i].Cells[2].Value = dt.Rows[i]["PartyCode"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[4].Value = dt.Rows[i]["BillNo"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[5].Value =Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdPurchaseBill.Rows[i].Cells[6].Value = dt.Rows[i]["RoundAmount"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[7].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[8].Value = dt.Rows[i]["PurchaseBillType"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[9].Value = dt.Rows[i]["NBillTypeNo"].ToString();
                        }*/
                    
                }
                else
                {
                    //GrdPurchaseBill.Rows.Clear();
                    dt = BL.SelectNonAccPurDetails("", "FillGrid1", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        GrdPurchaseBill.AutoGenerateColumns = false;
                        GrdPurchaseBill.DataSource = dt;
                        SW.SWRowHeaderNo(GrdPurchaseBill);
                    }
                    else
                    {
                        GrdPurchaseBill.AutoGenerateColumns = false;
                        GrdPurchaseBill.DataSource = dt;
                        GrdPurchaseBill.Refresh();
                    }
                       /* for (int i = 0; i < dt.Rows.Count; i++)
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
                            GrdPurchaseBill.Rows[i].Cells[8].Value = dt.Rows[i]["PurchaseBillType"].ToString();
                            GrdPurchaseBill.Rows[i].Cells[9].Value = dt.Rows[i]["NBillTypeNo"].ToString();
                        }*/
                    
                }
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
                Callsearch("SVocherNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                        Callsearch("SVocherNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SVocherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
            //            dt = BL.SelectPurDetails(TxtSVocherNo.Text, "SelectHd", "", "", "", "");
            //        }
            //        else if (TxtTo.Text != "" && TxtFrom.Text != "")
            //        {
            //            dt = BL.SelectPurDetails(TxtSVocherNo.Text, "FromDt2", "", TxtFrom.Text, TxtTo.Text, "");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                if (e.KeyChar != (int)Keys.Escape)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
            //try
            //{
            //    if (TxtSPartyCode.Text != "")
            //    {
            //        if (TxtTo.Text == "" && TxtFrom.Text == "")
            //        {
            //            dt = BL.SelectPurDetails(TxtSPartyCode.Text, "TextChanged1", "", "", "", "");
            //        }
            //        else if (TxtTo.Text != "" && TxtFrom.Text != "")
            //        {
            //            dt = BL.SelectPurDetails(TxtSPartyCode.Text, "TextChanged1", "", TxtFrom.Text, TxtTo.Text, "");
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

        private void TbCtrlPurchaseBill_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (app == 1)
                {
                    if (TbCtrlPurchaseBill.SelectedTab.Text == "Edit")
                    {
                        TbCtrlPurchaseBill.SelectedTab = Add;
                    }
                }

                if (TbCtrlPurchaseBill.SelectedTab.Text == "Edit")
                {
                SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
                    FillGrid("Load");
                    StrAction = "Cancel";
                    SW.SWCntrlsClear(this);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    EnterLeave();
                   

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
                    if (GrdPurchaseBill.CurrentCell.ColumnIndex == 10)
                    {
                    SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
                        //FrmPurchesBillEntry_Activated("", e);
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
                        DisplayService(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectService");
                        AccountTotalCal();
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "PURCHASE BILL");
                        if (DTValue.Rows.Count > 0)
                        {
                            PDebitTotal = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PDebitTotal = 0;
                        }
                        if (CmbGRN.Text == "With GRN")
                        {
                            if (CmbPurBillType.Text != "Labour Bill")
                            {
                                txtTdsValue.Text = "0.00";
                            }
                        }
                        DTP1.Enabled = true;
                        TxtPartyCode.Enabled = false;
                        TbCtrlPurchaseBill.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPurchaseBill.CurrentCell.ColumnIndex == 11)
                    {
                    SW.SetFunctionalrights("Accounts", "Non Accounts Purchase Bill");
                        //FrmPurchesBillEntry_Activated("", e);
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
                                                DeleteDtData = BL.SelectNonAccPurDetails(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", "", "", "", "");
                                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "GPB", "Delete");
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
                                                FillGrid("Load");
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

        public void DisplayService(string voucherno, string Type)
        {
            DataTable DtService = new DataTable();
            DtService = BL.SelectNonAccPurDetails(voucherno, Type, "", "", "", "", "", "", "", "");
            if (DtService.Rows.Count > 0)
            {
                GrdService.Rows.Clear();
                for (int i = 0; i < DtService.Rows.Count; i++)
                {
                    GrdService.Rows[i].Cells[0].Value = DtService.Rows[i]["ServiceCode"].ToString(); 
                    GrdService.Rows[i].Cells[1].Value = DtService.Rows[i]["ServiceName"].ToString();  
                    GrdService.Rows[i].Cells[2].Value = DtService.Rows[i]["Amount"].ToString();
                    GrdService.Rows[i].Cells[4].Value = DtService.Rows[i]["GSTLedger"].ToString();  
                    GrdService.Rows[i].Cells[5].Value = DtService.Rows[i]["GstPercentage"].ToString();  
                    GrdService.Rows[i].Cells[6].Value = DtService.Rows[i]["CGstPercentage"].ToString();  
                    GrdService.Rows[i].Cells[7].Value = DtService.Rows[i]["CGstAmount"].ToString();  
                    GrdService.Rows[i].Cells[8].Value = DtService.Rows[i]["SGstPercentage"].ToString();  
                    GrdService.Rows[i].Cells[9].Value = DtService.Rows[i]["SGstAmount"].ToString();  
                    GrdService.Rows[i].Cells[10].Value = DtService.Rows[i]["IGstPercentage"].ToString();  
                    GrdService.Rows[i].Cells[11].Value = DtService.Rows[i]["IGstAmount"].ToString();  
                    GrdService.Rows[i].Cells[12].Value = 0.00;  
                    GrdService.Rows[i].Cells[13].Value = 0.00;  
                    GrdService.Rows[i].Cells[14].Value = DtService.Rows[i]["TotalAmount"].ToString();
                    GrdService.Rows[i].Cells[15].Value = DtService.Rows[i]["CGSTLedger"].ToString();
                    GrdService.Rows[i].Cells[16].Value = DtService.Rows[i]["SGSTLedger"].ToString();
                    GrdService.Rows[i].Cells[17].Value = DtService.Rows[i]["IGSTLedger"].ToString();  
                    //GrdService.Rows[i].Cells[18].Value = DtService.Rows[i]["UTGSTLedgerCode"].ToString();
                }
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
            //                    dt = BL.SelectPurDetails("", "FromDt1", "", TxtFrom.Text, TxtTo.Text, "");
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    dt = BL.SelectPurDetails(TxtSVocherNo.Text, "", "", TxtFrom.Text, TxtTo.Text, "");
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
            //                    dt = BL.SelectPurDetails("", "FromDt1", "", TxtFrom.Text, TxtTo.Text, "");
            //                }
            //                else if (TxtSVocherNo.Text != "")
            //                {
            //                    dt = BL.SelectPurDetails(TxtSVocherNo.Text, "", "", TxtFrom.Text, TxtTo.Text, "");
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
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                                if (e.RowIndex == 1 )
                                {
                                    DtAccountDet.Rows.Clear();
                                    for (int i = 0; i < GrdBill.RowCount - 1; i++)
                                    {
                                        string strAccCode = "";
                                        string strAccName = "";
                                        string MainCode = "";
                                        String GSTName = "";
                                        double amount = 0;
                                        DataRow DRow8;
                                      
                                       
                                      
                                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells["MatCode"].Value)))
                                        {
                                            if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["MatCode"].Value)))
                                            {

                                                MainCode = Convert.ToString(GrdBill.Rows[i].Cells["LedgerCode"].Value);
                                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);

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
                                                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["CGSTAmount"].Value);
                                                            }
                                                            else
                                                            {
                                                                strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                                GSTName = "CGST";
                                                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["SGSTAmt"].Value);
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
                                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells["IGSTAmt"].Value);
                                                    }
                                                    if (!string.IsNullOrEmpty(strAccCode))
                                                    {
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
                                    }

                                    string LedgerCode = "";
                                    double amount1 = 0;
                                    for (int m = 0; m < GrdService.Rows.Count; m++)
                                    {
                                        if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[0].Cells[0].Value)))
                                        {
                                            if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[m].Cells[0].Value)))
                                            {

                                                LedgerCode = Convert.ToString(GrdService.Rows[m].Cells[4].Value);
                                                amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[2].Value);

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
                                                    string strAccCode = "", strAccName = "", GSTName = "";
                                                    if (js == 2)
                                                    {

                                                        if (!string.IsNullOrEmpty(LedgerCode))
                                                        {
                                                            if (j == 0)
                                                            {
                                                                strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", LedgerCode); ;
                                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                                GSTName = "SGST";
                                                                amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[9].Value);
                                                            }
                                                            else
                                                            {
                                                                strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", LedgerCode); ;
                                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                                GSTName = "CGST";
                                                                amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[7].Value);
                                                            }
                                                        }
                                                        else
                                                        {
                                                            strAccCode = ""; strAccName = ""; amount1 = 0.00;
                                                        }
                                                    }
                                                    else
                                                    {
                                                        strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", LedgerCode);
                                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                        GSTName = "IGST";
                                                        amount1 = Convert.ToDouble(GrdService.Rows[m].Cells[11].Value);
                                                    }
                                                    if (!string.IsNullOrEmpty(strAccCode))
                                                    {
                                                        DataRow DRow8;
                                                        DRow8 = DtAccountDet.NewRow();
                                                        DRow8["ProductCode"] = Convert.ToString(strAccCode);
                                                        DRow8["MainGroup"] = Convert.ToString(GSTName);
                                                        DRow8["AccCode"] = Convert.ToString(strAccCode);
                                                        DRow8["AccName"] = Convert.ToString(strAccName);
                                                        DRow8["Value"] = Convert.ToDouble(amount1);
                                                        DtAccountDet.Rows.Add(DRow8);
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    int intCount = 1  ;    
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
                                                    DRow10["AccountNAme"] =  Account.AccName;
                                                    DRow10["Credit"] = "0";
                                                    DRow10["Debit"] =Account.Value;                                                   
                                                    DtAccountDetGST.Rows.Add(DRow10);
                                                                                     
                                            intCount = intCount + 1;
                                        }
                                    }
                                    if(DtAccountDetGST.Rows.Count>0)
                                    {

                                        if(DtAccountDetGST.Rows.Count==1)
                                        {
                                          GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                        }
                                        else  if(DtAccountDetGST.Rows.Count==2)
                                        {
                                          GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value =  DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                        }
                                        else  if(DtAccountDetGST.Rows.Count==3)
                                        {
                                          GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value =  DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+1].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value =  DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+1].Cells[4].Value = "0.00";
                                        }
                                        else  if(DtAccountDetGST.Rows.Count==4)
                                        {
                                          GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value =  DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+1].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value =  DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+2].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value =  DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+3].Cells[4].Value = "0.00";

                                        }
                                        else  if(DtAccountDetGST.Rows.Count==5)
                                        {
                                          GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                              GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value =  DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+1].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value =  DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+2].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value =  DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+3].Cells[4].Value = "0.00";
                                              GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[1].Value =  DtAccountDetGST.Rows[4]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[2].Value = DtAccountDetGST.Rows[4]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[3].Value = DtAccountDetGST.Rows[4]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+4].Cells[4].Value = "0.00";
                                        }
                                        else  if(DtAccountDetGST.Rows.Count==6)
                                        {
                                          GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                          GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";

                                             GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value =  DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+1].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value =  DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+2].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value =  DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value =  DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+3].Cells[4].Value = "0.00";
                                              GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[1].Value =  DtAccountDetGST.Rows[4]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[2].Value = DtAccountDetGST.Rows[4]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 4].Cells[3].Value = DtAccountDetGST.Rows[4]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+4].Cells[4].Value = "0.00";
                                             GrdAccount.Rows.Add();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[1].Value =  DtAccountDetGST.Rows[5]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[2].Value = DtAccountDetGST.Rows[5]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 5].Cells[3].Value = DtAccountDetGST.Rows[5]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex+5].Cells[4].Value = "0.00";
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
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();
        }


        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {


                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                }
                else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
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
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                //{

                //    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                //}
               
                if(StrAction == "Save")
                {
                    CodeGennew();
                    TxtVoucherDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                    
                }
                
                if (Convert.ToDateTime(TxtVoucherDate.Text) > DateTime.Now)
                {
                    TxtVoucherDate.Text = "";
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

        private void TxtVoucherDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtVoucherDate.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        CodeGennew();
                        string strmaxdate = "";
                        strmaxdate = SW.SWGetMaxDate("Tbl_PurchaseBillHd", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text);
                        if (strmaxdate != "")
                        {
                            ////if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                            ////{
                            ////    TxtVoucherDate.Text = "";
                            ////    MessageBox.Show("Invalid Date");
                            ////}
                           

                        }
                        if (Convert.ToDateTime(TxtVoucherDate.Text) > DateTime.Now)
                        {
                            TxtVoucherDate.Text = "";
                            MessageBox.Show("Voucher Date Should not be greater than Current Date");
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
            ////try
            ////{
            ////    string strmaxdate = "";
            ////    strmaxdate = SW.SWGetMaxDate("Tbl_PurchaseBillHd", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "LocationCode",TxtLocationCode.Text);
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

        private void GrdBill_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Data != "1")
                {
                    if (CmbGRN.Text == "Without GRN")
                    {
                        if (GrdBill.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                            FrmV.Show(this);
                        }
                    }
                    if (GrdBill.CurrentCell.ColumnIndex == 17)
                    {
                        Callsearch("GSTTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        private void FrmPurchesBillEntry_Activated(object sender, EventArgs e)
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
           
        }

        private void TxtPackingForwardingAmt_Validated(object sender, EventArgs e)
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "")
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }

                        String Temp1 = "";
                        Temp1 = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillCapHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp1 != "")
                        {
                            MessageBox.Show("Bill No Already Exist in Asset Journal No : '" + Temp1 + "'", CompanyName);
                            TxtBillNo.Clear();
                        }
                        String Temp2 = "";
                        Temp2 = SW.SWGetTblFld("VoucherNo", "Tbl_PurBillImportHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp2 != "")
                        {
                            MessageBox.Show("Bill No Already Exist in Import Purchase Bill Entry No : '" + Temp2 + "'", CompanyName);
                            TxtBillNo.Clear();
                        }
                        DataTable DtGrn = BL.SelectNonAccPurDetails("", "MovedBills", MdlAuto.StrAccYear, "", "", "", TxtPartyCode.Text, TxtBillNo.Text, "", "");
                        if (DtGrn.Rows.Count > 0)
                        {
                            MessageBox.Show("Bill No Already Exist in Expense Journal Entry No : '" + Convert.ToString(DtGrn.Rows[0]["VoucherNo"]) + "'", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                }
                else
                {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                    String Temp1 = "";
                    Temp1 = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillCapHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                    if (Temp1 != "")
                    {
                        MessageBox.Show("Bill No Already Exist in Asset Journal No : '" + Temp1 + "'", CompanyName);
                        TxtBillNo.Clear();
                    }
                    String Temp2 = "";
                    Temp2 = SW.SWGetTblFld("VoucherNo", "Tbl_PurBillImportHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                    if (Temp2 != "")
                    {
                        MessageBox.Show("Bill No Already Exist in Import Purchase Bill Entry No : '" + Temp2 + "'", CompanyName);
                        TxtBillNo.Clear();
                    }
                    DataTable DtGrn = BL.SelectNonAccPurDetails("", "MovedBills", MdlAuto.StrAccYear, "", "", "", TxtPartyCode.Text, TxtBillNo.Text, "", "");
                    if (DtGrn.Rows.Count > 0)
                    {
                        MessageBox.Show("Bill No Already Exist in Expense Journal Entry No : '" + Convert.ToString(DtGrn.Rows[0]["VoucherNo"]) + "'", CompanyName);
                        TxtBillNo.Clear();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                //dt = BL.SelectPurDetails("", "CostCenter", MdlAuto.StrAccYear, "", "");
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
                dt = BL.SelectNonAccPurDetails("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, "", "", "", "");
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
                        if (GrdCostCenter.Rows[i].Cells[0].Value.ToString() != "" && Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value)>0)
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtEDDesCode.Clear();
                    txtEdTaxPer.Text = "0.00";
                    TxtCessPer.Text = "0.00";
                    TxtShCessPer.Text = "0.00";
                    txtCVDPer.Text = "0.00";
                    txtAdditionalDuty.Text = "0.00";
                }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtSerTaxDesName.Clear();
                    txtSerTaxDesCode.Clear();
                    txtServiceTaxPer.Text = "0.00";
                    txtSerCessPer.Text = "0.00";
                    txtSerShPer.Text = "0.00";
                }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtTaxDesCode.Clear();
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
                if (CboServiceType.Text != "")
                {
                    if (CboServiceType.Text == "FREIGHT (S.T 100% PROVIDER)" || CboServiceType.Text == "FREIGHT (S.T PAYABLE BY TRANSPORTER)" || CboServiceType.Text == "TRANSPORTATION")
                    {
                        dt = BL.SelectNonAccPurDetails(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        if (TxtSubTotal.Text != "")
                        {
                            if (dt.Rows.Count > 0)
                            {
                                if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                                {
                                    txtTaxablePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                                    double St = Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtFreight.Text);
                                    txtTaxableValue.Text = (St * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                                }
                                else
                                {
                                    txtTaxablePer.Text = "0.00";
                                    txtTaxableValue.Text = (Convert.ToDouble(TxtSubTotal.Text)).ToString();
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
                    else
                    {
                        dt = BL.SelectNonAccPurDetails(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        if (TxtSubTotal.Text != "")
                        {
                            if (dt.Rows.Count > 0)
                            {
                                if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                                {
                                    txtTaxablePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                                    txtTaxableValue.Text = (Convert.ToDouble(TxtSubTotal.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                                }
                                else
                                {
                                    txtTaxablePer.Text = "0.00";
                                    txtTaxableValue.Text = (Convert.ToDouble(TxtSubTotal.Text)).ToString();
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
                }
                else
                {
                    txtTaxablePer.Text = "0.00";
                    txtTaxableValue.Text = "0.00";
                    txtProviderPer.Text = "0.00";
                    txtProviderValue.Text = "0.00";
                    txtReceipientPer.Text = "0.00";
                    txtReceipientValue.Text = "0.00";
                }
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
                                if (e.RowIndex == 1)
                                {
                                    int intRowNo = e.RowIndex;

                                    if (chkEdEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                        {
                                            if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                            }

                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtEdAccCode.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtEdAccName.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = TxtEdAmount.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";


                                            if (Convert.ToDouble(TxtCessAmt.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtCessAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtCessAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtCessAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            }
                                            if (Convert.ToDouble(TxtShCessAmt.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtShCessAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtShCessAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtShCessAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            }

                                            //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                            //{
                                            //    GrdAccount.Rows.Add();
                                            //    intRowNo = intRowNo + 1;
                                            //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                            //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                            //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                            //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            //}
                                        }
                                        else if (Convert.ToDouble(txtCVDPer.Text) > 0 && Convert.ToDouble(txtCVDAmount.Text) > 0)
                                        {
                                            if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                            }
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtEdAccCode.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtEdAccName.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text);
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                            //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                            //{
                                            //    GrdAccount.Rows.Add();
                                            //    intRowNo = intRowNo + 1;
                                            //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                            //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                            //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                            //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            //}
                                        }
                                    }
                                    
                                    if (ChkSerTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtServiceTaxPer.Text) > 0 && Convert.ToDouble(txtServiceTaxValue.Text) > 0)
                                        {
                                            //if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                            }
                                            GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtSerTaxPerAcc.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtSerTaxAccName.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = txtServiceTaxValue.Text;
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                            if (Convert.ToDouble(txtSerCessValue.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtSerCessPerAcc.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtSerCessAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = txtSerCessValue.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            }
                                            if (Convert.ToDouble(txtSerShValue.Text) > 0)
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtSerShCessPerAcc.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtSerShCessAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = txtSerShValue.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            }

                                            //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                            //{
                                            //    GrdAccount.Rows.Add();
                                            //    intRowNo = intRowNo + 1;
                                            //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                            //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                            //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                            //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                            //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                            //}
                                        }
                                    }
                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                        {
                                            if ((Convert.ToDouble(txtCVDAmount.Text) > 0 && Convert.ToDouble(txtAdditionalDuty.Text) > 0)) // Cvd  Amount
                                            {


                                                //if (intRowNo != e.RowIndex)  
                                                //{
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                //}
                                               
                                                
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtSTAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                                //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                                //{
                                                //    GrdAccount.Rows.Add();
                                                //    intRowNo = intRowNo + 1;
                                                //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                                //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                                //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                                //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                //}
                                            }
                                            else if ((Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0))
                                            {
                                                if((chkEdEligible.Checked == true))
                                                {
                                                //if (intRowNo != e.RowIndex)
                                                //{
                                                    GrdAccount.Rows.Add();
                                                    intRowNo = intRowNo + 1;
                                                //}
                                                }
                                                else
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                     GrdAccount.Rows.Add();
                                                     intRowNo = intRowNo + 1;
                                                    }
                                                }
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtSTAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                                //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                                //{
                                                //    GrdAccount.Rows.Add();
                                                //    intRowNo = intRowNo + 1;
                                                //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                                //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                                //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                                //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                //}
                                            }
                                            else
                                            {

                                               if(Convert.ToDouble(TxtSTAmt.Text) > 0) 
                                                {

                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    intRowNo = intRowNo + 1;
                                                }
                                               // GrdAccount.Rows.Add();
                                               // intRowNo = intRowNo + 1;
                                              
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = TxtSTAmt.Text;
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                
                                                }

                                                //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                                //{
                                                //    GrdAccount.Rows.Add();
                                                //    intRowNo = intRowNo + 1;
                                                //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                                //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                                //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                                //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                //}
                                            }
                                        }
                                    }
                                    
                                    //if (Convert.ToDouble(TxtFreight.Text) > 0)
                                    //{
                                    
                                    //    if (intRowNo != e.RowIndex)
                                    //    {
                                    //        GrdAccount.Rows.Add();
                                    //        intRowNo = intRowNo + 1;
                                    //    }
                                    //    else
                                    //    {
                                    //        if (Convert.ToDouble(TxtSTAmt.Text) > 0)
                                    //        {
                                    //            GrdAccount.Rows.Add();
                                    //            intRowNo = intRowNo + 1;
                                    //        }
                                    //    }

                                    //    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                    //    GrdAccount.Rows[intRowNo].Cells[1].Value = "A00410";
                                    //    GrdAccount.Rows[intRowNo].Cells[2].Value = "FREIGHT - PURCHASE";
                                    //    GrdAccount.Rows[intRowNo].Cells[3].Value = TxtFreight.Text;
                                    //    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                    //}
                                }
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                GrdAccount.Rows[e.RowIndex].Cells[1].Value = TxtPartyCode.Text;
                                GrdAccount.Rows[e.RowIndex].Cells[2].Value = TxtPartyName.Text;
                                GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                GrdAccount.Rows[e.RowIndex].Cells[4].Value = TxtNetTot.Text;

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
                                    GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = TxtTDSAccCode.Text;
                                    GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = TxtTDSAccName.Text;
                                    GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = TxtTDSAmt.Text;
                                }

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
                                    dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text);
                                }
                                if (ChkSerTaxEligible.Checked == false)
                                {
                                    dblgrandtotal = dblgrandtotal + Convert.ToDouble(txtServiceTaxValue.Text) + Convert.ToDouble(txtSerCessValue.Text) + Convert.ToDouble(txtSerShValue.Text);
                                }
                                if (chkSaleTaxEligible.Checked == false)
                                {
                                    dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtSTAmt.Text);
                                }
                                if (ChkEdIncluded.Checked == true)
                                {
                                    dblgrandtotal = dblgrandtotal - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                                }

                                GrdAccount.Rows[0].Cells[3].Value = (dblgrandtotal + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text)).ToString();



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
                        DataTable dts = new DataTable();
                        dts = BL.SelectNonAccPurDetails(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                                //if (GrdCostCenter.Rows.Count <= 1)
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

                                dt = BL.SelectCostCenterPending(TxtVoucherNo.Text, "CostCenter", MdlAuto.StrAccYear, GrdAccount.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text, DtData4);
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        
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
            TxtTdsServiceTax.Text ="0.00";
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
                    dts = BL.SelectNonAccPurDetails(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                    if (dts.Rows.Count > 0)
                    {
                        PnlCostCenter.Visible = true;
                        PnlCostCenter.BringToFront();
                        GrdCostCenter.Rows.Clear();
                        txtTotalAmount.Text = TxtGrandTot.Text;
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
                        }
                        else
                        {
                            //if (StrAction == "Save")
                            //{
                            dt = BL.SelectNonAccPurDetails("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, "", "", "", "");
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
              //  string VocherNo = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
                dt4 = BL.SelectNonAccPurDetails(VocheNo, "SelectCostCenter", "", "", "", "", "", "", "", "");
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
                            //    dt = BL.SelectPurDetails("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text);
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                FrmV.Show(this);
            }
            else
            {
                // e.SuppressKeyPress = false;
            }
        }

        private void GrdBill_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void txttaxDescriptionName_TextChanged(object sender, EventArgs e)
        {

        }

        private void ChkRndAmt_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtPackingForwardingPercent_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtBillAmt_TextChanged(object sender, EventArgs e)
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
                        e.Handled = false;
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

        private void txtCVDAmount_Validated(object sender, EventArgs e)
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

        private void txtAdditionalDuty_Validated(object sender, EventArgs e)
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

        private void CmbSTType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbSTType.Text == "CST")
            {
                CmbBillType.Text = "FORM C";
                chkSaleTaxEligible.Checked = false;
            }
            else
            {
                CmbBillType.Text = "";
                chkSaleTaxEligible.Checked = true;
            }
        }

        private void GrdAccount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
            {
                GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
            }
            else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
            {
                GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
            }
        }

        private void TxtPackingForwardingAmt_Validated_1(object sender, EventArgs e)
        {
           
        }

        private void ChkEdIncluded_Click(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        
        private void ChkEdIncluded_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtSLocationCode.Clear();
                    txtSLocationName.Clear();
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void TxtSGRNNo_DoubleClick(object sender, EventArgs e)
        {
            if (CmbSGRNType.Text == "With GRN")
            {
                Callsearch("SGRNType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                FrmV.Show(this);
            }
        }

        private void TxtSGRNNo_Enter(object sender, EventArgs e)
        {
            if (CmbSGRNType.Text == "With GRN")
            {
                if (TxtSGRNNo.Text == "Press F1 For Help")
                {
                    TxtSGRNNo.Text = "";
                    TxtSGRNNo.ForeColor = Color.Black;
                }
            }
        }

        private void TxtSGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSGRNType.Text == "With GRN")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SGRNType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        if (e.KeyCode == Keys.Back)
                        {
                            TxtSGRNNo.Clear();
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSGRNType.Text == "With GRN")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                        Callsearch("SGRNType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else if (e.KeyChar == (int)Keys.Back)
                    {
                        TxtSGRNNo.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_Leave(object sender, EventArgs e)
        {
            if (CmbSGRNType.Text == "With GRN")
            {
                if (TxtSGRNNo.Text.Length == 0)
                {
                    TxtSGRNNo.Text = "Press F1 For Help";
                    TxtSGRNNo.ForeColor = Color.LightGray;
                }
            }
        }

        private void TxtSPartyName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SPartyCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
            FrmV.Show(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        private void BtnSProcess_Click(object sender, EventArgs e)
        {
            Emp();
            LoadGrid();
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
            if (TxtSGRNNo.Text == "Press F1 For Help")
            {
                TxtSGRNNo.Text = "";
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
            if (TxtSGRNNo.Text == "")
            {
                TxtSGRNNo.ForeColor = Color.Gray;
                TxtSGRNNo.Text = "Press F1 For Help";
                this.TxtSGRNNo.Leave += new System.EventHandler(this.TxtSGRNNo_Leave);
                this.TxtSGRNNo.Enter += new System.EventHandler(this.TxtSGRNNo_Enter);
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

        private void LoadGrid()
        {
            try
            {
                //GrdPurchaseBill.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.SelectNonAccPurDetails(TxtSVocherNo.Text, "BtnProcessGrid", SW.AccountYear(), TxtFrom.Text, TxtTo.Text, txtSLocationCode.Text, TxtSPartyCode.Text, TxtSBillNo.Text, CmbSGRNType.Text, TxtSGRNNo.Text);
                if (dt.Rows.Count > 0)
                {

                    GrdPurchaseBill.AutoGenerateColumns = false;
                    GrdPurchaseBill.DataSource = dt;
                    SW.SWRowHeaderNo(GrdPurchaseBill);


                  /*  for (int i = 0; i < dt.Rows.Count; i++)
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
                        GrdPurchaseBill.Rows[i].Cells[8].Value = dt.Rows[i]["PurchaseBillType"].ToString();
                        GrdPurchaseBill.Rows[i].Cells[9].Value = dt.Rows[i]["NBillTypeNo"].ToString();
                    }*/
                }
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

            TxtSGRNNo.ForeColor = Color.Gray;
            TxtSGRNNo.Text = "Press F1 For Help";
            this.TxtSGRNNo.Leave += new System.EventHandler(this.TxtSGRNNo_Leave);
            this.TxtSGRNNo.Enter += new System.EventHandler(this.TxtSGRNNo_Enter);

            TxtSBillNo.ForeColor = Color.Gray;
            TxtSBillNo.Text = "Press F1 For Help";
            this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
            this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
        }

        private void GrdGRN_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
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
                EnterLeave();
                FillGrid("Load");
                CmbSGRNType.SelectedIndex = -1;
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

        private void TxtBillNo_Validated_1(object sender, EventArgs e)
        {
            //DataTable dt1 = new DataTable();
            //dt1 = BL.SelectExpenseJournal(TxtBillNo.Text, "BillExist", MdlAuto.StrAccYear, "", "", TxtPartyCode.Text);
            //if (dt1.Rows.Count > 0)
            //{
            //    if (Convert.ToDouble(dt1.Rows[0][0].ToString()) > 0)
            //    {
            //        MessageBox.Show(""+ TxtBillNo.Text +"" + "  For Party Already Exist");
            //        TxtBillNo.Text = "";
            //        TxtBillNo.Focus();
            //    }
            //    //GrdBills.Rows[e.RowIndex].Cells[1].Value = "";
            //    //MessageBox.Show("Already Exist");
            //}
           
        }

        private void CmbSGRNType_Click(object sender, EventArgs e)
        {
           
        }
        

        private void CmbSGRNType_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtBillAmt_Enter(object sender, EventArgs e)
        {
           
        }

        private void txtServiceTaxPer_Enter(object sender, EventArgs e)
        {
            txtServiceTaxPer.SelectAll();
        }

        private void txtSerCessPer_Enter(object sender, EventArgs e)
        {
            txtSerCessPer.SelectAll();
        }

        private void txtSerShPer_Enter(object sender, EventArgs e)
        {
            txtSerShPer.SelectAll();
        }

        private void TxtTDSPer_Enter(object sender, EventArgs e)
        {
            TxtTDSPer.SelectAll();
        }

        private void TxtPackingForwardingAmt_Enter(object sender, EventArgs e)
        {
          
        }

       

        private void TxtDiscountAmt_Enter(object sender, EventArgs e)
        {
            TxtDiscountAmt.SelectAll();
        }

        private void TxtOtherCharge_Enter(object sender, EventArgs e)
        {
            TxtOtherCharge.SelectAll();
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

        private void TxtTdsServiceTax_Enter(object sender, EventArgs e)
        {
            TxtTdsServiceTax.SelectAll();
        }

        private void txtOthers_Enter(object sender, EventArgs e)
        {
            txtOthers.SelectAll();
        }

        private void txtProvisions_Enter(object sender, EventArgs e)
        {
            txtProvisions.SelectAll();
        }

        private void txtReimbursement_Enter(object sender, EventArgs e)
        {
            txtReimbursement.SelectAll();
        }

        private void txtTaxablePer_Enter(object sender, EventArgs e)
        {
            txtTaxablePer.SelectAll();
        }

        private void txtProviderPer_Enter(object sender, EventArgs e)
        {
            txtProviderPer.SelectAll();
        }

        private void txtReceipientPer_Enter(object sender, EventArgs e)
        {
            txtReceipientPer.SelectAll();
        }

        private void txtEdTaxPer_Enter(object sender, EventArgs e)
        {
            txtEdTaxPer.SelectAll();
        }

        private void TxtCessPer_Enter(object sender, EventArgs e)
        {
            TxtCessPer.SelectAll();
        }

        private void TxtShCessPer_Enter(object sender, EventArgs e)
        {
            TxtShCessPer.SelectAll();
        }

        private void CmbSGRNType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbSGRNType.Text == "Without GRN")
            {
                label37.Hide();
                TxtSGRNNo.Hide();
            }
            else
            {
                label37.Show();
                TxtSGRNNo.Show();
            }
        }

        private void GrdGRN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GrdGRN_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 0)
            {
                if (GrdGRN.CurrentRow.Cells["Select"].Value != null)
                {
                    if (GrdGRN.CurrentRow.Cells["Select"].Value.ToString() == "True")
                    {
                        string strGrnNo = GrdGRN.CurrentRow.Cells["GRNNo"].Value.ToString();

                        for (int i = 0; i <= GrdGRN.Rows.Count - 1; i++)
                        {
                            if (GrdGRN.Rows[i].Cells["GRNNo"].Value != null)
                            {
                                if (strGrnNo == GrdGRN.Rows[i].Cells["GRNNo"].Value.ToString())
                                {
                                  //  GrdGRN.Rows[i].Cells["Select"].Value = true;
                                }
                            }
                        }
                    }
                }
            }
            if (GrdGRN.CurrentRow.Cells["BilledQty"].Value != null)
            {
                for (int i = 0; i <= GrdGRN.Rows.Count - 1; i++)
                {
                    //if (Convert.ToDouble(GrdGRN.CurrentRow.Cells["ShortageQty"].Value) > 0)
                    //{
                    //}
                    //else
                    {
                        double a = Convert.ToDouble(GrdGRN.Rows[i].Cells["AdvisedQty"].Value.ToString());
                        double b = Convert.ToDouble(GrdGRN.Rows[i].Cells["BilledQty"].Value.ToString());
                        GrdGRN.CurrentRow.Cells["ShortageQty"].Value = Convert.ToDouble(GrdGRN.CurrentRow.Cells["ReceivedQuantity"].Value.ToString()) - Convert.ToDouble(GrdGRN.CurrentRow.Cells["AdvisedQty"].Value.ToString());
                        GrdGRN.CurrentRow.Cells["BilledQty"].Value = Convert.ToDouble(GrdGRN.CurrentRow.Cells["ReceivedQuantity"].Value.ToString());
                        if (b > a)
                        {
                            MessageBox.Show("Billed Qty should not be greater than Advised Qty");
                            return;
                        }
                    }
                    //}
                }
            }



            if (GrdGRN.CurrentCell.ColumnIndex == 13)
            {

                GrdGRN.Columns[13].ReadOnly = true;
            }

        }

        private void txtTdsTypeCode_TextChanged(object sender, EventArgs e)
        {

        }

       

        public void LedgerCall(string VoucherNo)
        {
            StrAction = "Cancel";
            SW.SWFormButtonStatus(this, StrAction);
            GrdGRN.Rows.Clear();
            GrdBill.Rows.Clear();
            GrdAccount.Rows.Clear();
            SW.SWCntrlsClear(this);
            DtData4.Rows.Clear();
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            string Vouch = Convert.ToString(VoucherNo);
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_PurchaseBillHd", "VoucherNo", VoucherNo);
            TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            TxtVoucherDate.Text = Convert.ToDateTime(SW.SWGet_Name("VoucherDate", "Tbl_PurchaseBillHd", "VoucherNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable("SelectHd", VoucherNo);
            DisplayGRNDetails("SelectGRN", VoucherNo);
            DisplayAccountDetails("SelectAccount", VoucherNo);
            DisplayItemDetails("SelectBill", VoucherNo);
            DisplayCostCentre(VoucherNo, "SelectCostCentre");
            DisplayService(VoucherNo, "SelectService");
            AccountTotalCal();
            this.Edit.Hide();
            SW.SWFormButtonStatus(this, "Update");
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

        private void TxtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "PurchaseBillLastVoucher", "");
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
                        Dt = BL.SelectNarration("", "PurchaseBillLastLedger", Acccode);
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


        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlPurchaseBill, e);
            base.OnKeyDown(e);
           
        }

        private void cmbtds_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void BtnPending_Click(object sender, EventArgs e)
        {
            PopUp pop = new PopUp();
            pop.Data(PopUp.PurchaseBillItem, this, "Purchase Bill", GrdGRN);
            pop.ShowDialog();
        }

        private void CallAccountDetails()
        {
            //GrdAccount.Rows.Clear();
            //int intCount = 0;
            //string strAccCode = "";
            //string strAccName = "";
            //string MainCode = "";
            //double amount = 0;
            //DataRow DRow8;

             
            //    DtAccountDet.Rows.Clear();
            //    if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
            //    {
            //        for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
            //        {

            //            if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["MatCode"].Value)))
            //            {

            //                MainCode = Convert.ToString(GrdBill.Rows[i].Cells["LedgerCode"].Value);
            //                amount = Convert.ToDouble(GrdBill.Rows[i].Cells["AssessableValue"].Value);

            //                if (!string.IsNullOrEmpty(MainCode))
            //                {
            //                    strAccCode = MainCode;
            //                    strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", MainCode);
            //                }
            //                else
            //                {
            //                    strAccCode = ""; strAccName = "";
            //                }

            //                DRow8 = DtAccountDet.NewRow();
            //                DRow8["ProductCode"] = Convert.ToString(strAccCode);
            //                DRow8["MainGroup"] = "";
            //                DRow8["AccCode"] = Convert.ToString(strAccCode);
            //                DRow8["AccName"] = Convert.ToString(strAccName);
            //                DRow8["Value"] = Convert.ToDouble(amount);
            //                DtAccountDet.Rows.Add(DRow8);

            //            }
            //        }

            //        var Results = from row in DtAccountDet.AsEnumerable()
            //                      select row;

            //        DataTable Found = new DataTable();
            //        if (Results.Any())
            //        {
            //            Found = Results.CopyToDataTable();
            //        }

            //        if (Found.Rows.Count > 0)
            //        {
            //            var newSort = from row in DtAccountDet.AsEnumerable()
            //                          group row by new { AccCode = row.Field<string>("AccCode"), AccName = row.Field<string>("AccName") } into grp
            //                          select new
            //                          {
            //                              AccCode = grp.Key.AccCode,
            //                              AccName = grp.Key.AccName,
            //                              Value = grp.Sum(r => r.Field<double>("Value"))
            //                          };
            //            foreach (var Account in newSort)
            //            {
            //                GrdAccount.Rows.Add();
            //                GrdAccount.Rows[intCount].Cells[0].Value = "BY";
            //                GrdAccount.Rows[intCount].Cells[1].Value = Account.AccCode;
            //                GrdAccount.Rows[intCount].Cells[2].Value = Account.AccName;
            //                GrdAccount.Rows[intCount].Cells[4].Value = "0";
            //                GrdAccount.Rows[intCount].Cells[3].Value = Account.Value;
            //                intCount = intCount + 1;
            //            }
            //        }

              //  }

            

            
           
        }

        private void TxtEdAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbPurBillType.Text=="1st Stage Dealer" || CmbPurBillType.Text=="2nd Stage Dealer")
            {
                TxtEdAmount.ReadOnly = false;
            }
            else
            {
                TxtEdAmount.ReadOnly = true;
            }
        }

        private void TxtEdAmount_Validated(object sender, EventArgs e)
        {
            if (CmbPurBillType.Text == "1st Stage Dealer" || CmbPurBillType.Text == "2nd Stage Dealer")
            {
                CalculateNetTotal();
            }
        }

        private void GrdTaxDetails_Click(object sender, EventArgs e)
        {

        }

        private void GrdService_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdService.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Service");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                FrmV.Show(this);
            }

            if (GrdService.CurrentCell.ColumnIndex == 5)
            {
                Callsearch("GSTTaxSer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                FrmV.Show(this);
            }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                        FrmV.Show(this);
                    }


                    if (GrdService.CurrentCell.ColumnIndex == 5)
                    {
                        Callsearch("GSTTaxSer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        public void CalculateServiceValue()
        {
            if (GrdService.Rows.Count >= 1)
            {
                double Amount = 0, TotAmount = 0, GSTS=0,GSTI=0;
                for (int k = 0; k < GrdService.Rows.Count; k++)
                {
                    Amount = 0;
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdService.Rows[k].Cells[0].Value)))
                    {
                        Amount = Convert.ToDouble(GrdService.Rows[k].Cells[2].Value);
                        if (Convert.ToDouble(GrdService.Rows[k].Cells[5].Value) > 0.00)
                        {
                            if (LState == VState)
                            {
                                GSTS = Convert.ToDouble(GrdService.Rows[k].Cells[5].Value) / 2;
                                GSTI = 0.00;
                            }
                            else
                            {
                                GSTS = 0.00;
                                GSTI = Convert.ToDouble(GrdService.Rows[k].Cells[5].Value);
                            }
                        }
                        else
                        {
                            GSTS = 0.00;
                            GSTI = 0.00;
                        }
                        GrdService.Rows[k].Cells[6].Value = GSTS;
                        GrdService.Rows[k].Cells[8].Value = GSTS;
                        GrdService.Rows[k].Cells[10].Value = GSTI;

                        GrdService.Rows[k].Cells[7].Value = Math.Round((Amount * GSTS) / 100, 2);
                        GrdService.Rows[k].Cells[9].Value = Math.Round((Amount * GSTS) / 100, 2);
                        GrdService.Rows[k].Cells[11].Value = Math.Round((Amount * GSTI) / 100, 2);

                        GrdService.Rows[k].Cells[14].Value = Amount + Convert.ToDouble(GrdService.Rows[k].Cells[7].Value) + Convert.ToDouble(GrdService.Rows[k].Cells[9].Value) + Convert.ToDouble(GrdService.Rows[k].Cells[11].Value);
                        TotAmount = TotAmount + Amount;
                    }
                }
                TxtPackingForwardingAmt.Text = TotAmount.ToString();
            }
        }

        private void GrdService_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            CalculateServiceValue(); SubTotal();
            CalculateNetTotal();
            
        }


       
        public string Duedate()
        {
            DataTable DtData = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("GrnNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));

            for (int i = 0; i < GrdGRN.RowCount - 1; i++)
            {
                DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
                ch1 = (DataGridViewCheckBoxCell)GrdGRN.Rows[GrdGRN.Rows[i].Index].Cells[0];
                String Inkgs;

                if (Convert.ToString(GrdGRN.Rows[i].Cells["Select"].Value) == "True")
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
                    DRow["VoucherNo"] = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                    DRow["GrnNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["GRNNo"].Value);
                    DRow["DcNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["DCBillNo"].Value);
                    DRow["DcDate"] = Convert.ToString(GrdGRN.Rows[i].Cells["DCBillDate"].Value);
                    DRow["BillNo"] = Convert.ToString(GrdGRN.Rows[i].Cells["BillNo"].Value);
                    DRow["BillDate"] = Convert.ToString(GrdGRN.Rows[i].Cells["BillDate"].Value);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DataTable Dt = BL.GetDueDate(Convert.ToInt32(TxtDueDays.Text), DtAllocate);
            if (Dt.Rows.Count > 0)
            {
                return Dt.Rows[0]["DueDate"].ToString();
            }
            else
            {
                return "";
            }
        }

        private void GrdBill_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Data != "1")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdBill.CurrentCell.ColumnIndex == 17)
                    {
                        Callsearch("GSTTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
                e.Handled = true;
            }
        }

        private void GrdService_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (GrdService.CurrentCell.ColumnIndex == 5)
                {
                    Callsearch("GSTTaxSer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
               
            }
            e.Handled = true;
        }

        private void NBillType_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void DTP2_ValueChanged_1(object sender, EventArgs e)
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

        private void TxtBillAmt_Enter_1(object sender, EventArgs e)
        {
            TxtBillAmt.SelectAll();
        }

        private void TxtBillAmt_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtBillAmt_Leave_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillAmt.Text != "")
                {
                    double BillAmt, BillDiffAmt, DiffAmt;
                    BillAmt = 0; BillDiffAmt = 0; DiffAmt = 0;
                    DiffAmt = Convert.ToDouble(TxtBillBookingAmount.Text);

                    //BillAmt = Convert.ToDouble(TxtBillAmt.Text);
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

        private void TxtBillAmt_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void TxtBillDate_Enter_1(object sender, EventArgs e)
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

        private void TxtBillDate_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtBillDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtBillDate_Leave_1(object sender, EventArgs e)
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

        private void TxtPackingForwardingAmt_Enter_1(object sender, EventArgs e)
        {
            TxtPackingForwardingAmt.SelectAll();
        }

        private void TxtPackingForwardingAmt_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtPackingForwardingAmt_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void TxtPackingForwardingAmt_Validated_2(object sender, EventArgs e)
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

        private void TxtFreight_Enter_1(object sender, EventArgs e)
        {
            TxtFreight.SelectAll();
        }

        private void TxtFreight_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtFreight_TextChanged_1(object sender, EventArgs e)
        {
            if (CboServiceType.Text == "FREIGHT (S.T 100% PROVIDER)" || CboServiceType.Text == "FREIGHT (S.T PAYABLE BY TRANSPORTER)" || CboServiceType.Text == "TRANSPORTATION")
            {
                dt = BL.SelectNonAccPurDetails(CboServiceType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (TxtSubTotal.Text != "")
                {
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                        {
                            txtTaxablePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
                            double St = Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtFreight.Text);
                            txtTaxableValue.Text = (St * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                        }
                        else
                        {
                            txtTaxablePer.Text = "0.00";
                            txtTaxableValue.Text = (Convert.ToDouble(TxtSubTotal.Text)).ToString();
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
           

        }

        private void TxtFreight_Validated_1(object sender, EventArgs e)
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

        private void TxtDueDays_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtDueDays.Text), e);
        }

        private void TxtDueDays_Validated(object sender, EventArgs e)
        {
            if (Convert.ToInt32(TxtDueDays.Text) > 0)
            {
                TxtDueDt.Text = Convert.ToDateTime(Duedate()).ToString("dd/MM/yyyy");
            }
        }

        private void DtPDue_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDueDt.Text = Convert.ToDateTime(DtPDue.Text).ToString("dd/MM/yyyy");
                if (TxtDueDt.Text != "")
                {
                    if (SW.EntryDtChkLess("Due Date", Convert.ToDateTime(TxtDueDt.Text), Convert.ToDateTime(TxtBillDate.Text), "Bill Date") == false)
                    {
                        TxtDueDt.Text = "";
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

        private void TxtBillNo_Validated_2(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "")
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }

                        String Temp1 = "";
                        Temp1 = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillCapHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp1 != "")
                        {
                            MessageBox.Show("Bill No Already Exist in Asset Journal No : '" + Temp1 + "'", CompanyName);
                            TxtBillNo.Clear();
                        }
                        String Temp2 = "";
                        Temp2 = SW.SWGetTblFld("VoucherNo", "Tbl_PurBillImportHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp2 != "")
                        {
                            MessageBox.Show("Bill No Already Exist in Import Purchase Bill Entry No : '" + Temp2 + "'", CompanyName);
                            TxtBillNo.Clear();
                        }
                        DataTable DtGrn = BL.SelectNonAccPurDetails("", "MovedBills", MdlAuto.StrAccYear, "", "", "", TxtPartyCode.Text, TxtBillNo.Text, "", "");
                        if (DtGrn.Rows.Count > 0)
                        {
                            MessageBox.Show("Bill No Already Exist in Expense Journal Entry No : '" + Convert.ToString(DtGrn.Rows[0]["VoucherNo"]) + "'", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                }
                else
                {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                    String Temp1 = "";
                    Temp1 = SW.SWGetTblFld("VoucherNo", "Tbl_PurchaseBillCapHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                    if (Temp1 != "")
                    {
                        MessageBox.Show("Bill No Already Exist in Asset Journal No : '" + Temp1 + "'", CompanyName);
                        TxtBillNo.Clear();
                    }
                    String Temp2 = "";
                    Temp2 = SW.SWGetTblFld("VoucherNo", "Tbl_PurBillImportHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "AccountYear", TxtAccountYear.Text);
                    if (Temp2 != "")
                    {
                        MessageBox.Show("Bill No Already Exist in Import Purchase Bill Entry No : '" + Temp2 + "'", CompanyName);
                        TxtBillNo.Clear();
                    }
                    DataTable DtGrn = BL.SelectNonAccPurDetails("", "MovedBills", MdlAuto.StrAccYear, "", "", "", TxtPartyCode.Text, TxtBillNo.Text, "", "");
                    if (DtGrn.Rows.Count > 0)
                    {
                        MessageBox.Show("Bill No Already Exist in Expense Journal Entry No : '" + Convert.ToString(DtGrn.Rows[0]["VoucherNo"]) + "'", CompanyName);
                        TxtBillNo.Clear();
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

        private void TxtOtherCharge_Enter_1(object sender, EventArgs e)
        {
            TxtOtherCharge.SelectAll();
        }

        private void TxtOtherCharge_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumericMinus(Convert.ToString(TxtOtherCharge.Text), e);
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

        private void TxtOtherCharge_TextChanged_1(object sender, EventArgs e)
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

        private void TxtOtherCharge_Validated_1(object sender, EventArgs e)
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

        private void TxtDiscountAmt_Enter_1(object sender, EventArgs e)
        {
            TxtDiscountAmt.SelectAll();
        }

        private void TxtDiscountAmt_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Dealer")
                {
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

        private void TxtDiscountAmt_Validated_1(object sender, EventArgs e)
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

        private void TxtTotTax_KeyDown_1(object sender, KeyEventArgs e)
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

        private void TxtTotTax_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtTotTax_Validated_1(object sender, EventArgs e)
        {

            try
            {
                CalculateNetTotal();
                if (TxtBillAmt.Text != "")
                {
                    double BillAmt, BillDiffAmt, DiffAmt;
                    BillAmt = 0; BillDiffAmt = 0; DiffAmt = 0;
                    DiffAmt = Convert.ToDouble(TxtBillBookingAmount.Text);

                    //BillAmt = Convert.ToDouble(TxtBillAmt.Text);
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

        private void TxtBillType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BillType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        private void TxtBillType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("BillType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        private void TxtBillType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BillType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccountsPurchaseBillGST");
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

        private void TxtBillType_Enter(object sender, EventArgs e)
        {
            LblBillHlp.Visible = true;
        }

        private void TxtBillType_Leave(object sender, EventArgs e)
        {
            LblBillHlp.Visible = false;
        }

        private void CmbPurBillType_TextChanged(object sender, EventArgs e)
        {
            if (CmbPurBillType.Text != "")
            {
                DataTable dt = new DataTable();
                dt = BL.SelectNonAccPurDetails("", "BillTypeNo", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, TxtPartyCode.Text, CmbPurBillType.Text, "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtBillTypeNo.Text = Convert.ToString(dt.Rows[0]["TypeNo"]);
                }
            }
        }

        private void TbInner_SelectedIndexChanged(object sender, EventArgs e)
        {
            int intCount = 0;
            Double Tax = 0.00;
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
                    GrdTaxDetails[intCount + 1, 4] = Math.Round(Account.Value, 2);
                    Tax = Tax + Convert.ToDouble(GrdTaxDetails[intCount + 1, 4]);
                    intCount = intCount + 1;
                }
            }
            if (Convert.ToString(TxtTCSAmount.Text) != "")
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SW.SWGet_Name("TaxCode", "tbl_taxmaster", "TaxGroupName", "TCS");
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxGroupName", "TCS");
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();
            }
            SW.SWRowHeaderNocomp(GrdTaxDetails);
        }
         
    }
}