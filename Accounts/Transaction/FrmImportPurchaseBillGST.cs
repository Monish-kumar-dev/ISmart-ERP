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
    public partial class FrmImportPurchaseBillGST : Form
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
        String LState = "", VState = "";
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        //DataTable DtData4 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAccountDet = new DataTable();
        DataTable DtAccountDetGST = new DataTable();
        Double PTotalAmount = 0;
        //Bill Reference
        String txtAmount;
        DataTable DtDataBills = new DataTable();
        DataTable DtAllocateBills = new DataTable();
        int Flag_D_C_BR = 0; // 0 as Debit in New Ref // 1 as Credit in New Ref
        DataTable BillType = new DataTable();
        DataRow DRowBill;
        String CurrencyValue = "";
        String StrAction, StrErrorResult;
        int _intIncNo;
        string allow = "";
        string TotalVal = "";
        string FlagG;
        int CurrentRow = 0;

        public FrmImportPurchaseBillGST()
        {
            InitializeComponent();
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

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
            SW.SWCntrlsClear(this);
            Digit();
            GrdGRN.Rows.Clear();
            GrdBill.Rows.Clear();
            GrdAccount.Rows.Clear();
            GrdBillDetails.Rows.Clear();
            grdAttachement.Rows.Clear();
            DtData4.Rows.Clear();
            DTP1.Enabled = true;
            chkEdEligible.Checked = true;
            ChkRndAmt.Checked = true;
            txtTotalQty.Clear();
            txtTotAccValue.Clear();
            TxtTotalDebit.Clear();
            TxtTotalCredit.Clear();
            TxtRndAmt.Clear();
            TxtNetTot.Clear();
            TxtAmount.Clear();
            TxtmatCost.Clear();
            txtTotalSerValue.Clear();
            DtAllocateBills.Rows.Clear();
            GrdSupplierPayment.Rows.Clear();
            string Vouch = VoucherNo;
            TxtLocationCode.Text = SW.SWGet_Name("Locationcode", "Tbl_PurBillImportHd", "VoucherNo", VoucherNo);
            TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            TxtVoucherDate.Text = Convert.ToDateTime(SW.SWGet_Name("VoucherDate", "Tbl_PurBillImportHd", "VoucherNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable("SelectHd", Vouch);
            DisplayGRNDetails("SelectGRN", Vouch);
            DisplayAccountDetails("SelectAccount", Vouch);
            DisplayAttact("SelectAttachet", Vouch);
            DisplayItemDetails("SelectBill", Vouch);
            DisplayHeaderTable("SelectHd", Vouch);
            DisplayCostCentre(Vouch, "SelectCostCentre");
            DisplayBillDetails(Vouch);

            DtDataBills = new DataTable();
            DtDataBills = BL.SelectPurDetailsImport(Vouch, "SelectBillDetails", "", "", "", "", "", "", "", "");

            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            AccountTotalCal();
            SubTotal1();
            SubTotal2();
            AccountTotalCal();
            SW.SWFormButtonStatus(this, "Update");
        }
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "" && CmbPurBillType.Text!="")
            {
                if (CmbPurBillType.Text == "Purchase")
                {
                    FlagG = "PVI";
                }
                else if (CmbPurBillType.Text == "Asset")
                {
                    FlagG = "AVI";
                }
                TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtVoucherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_PurBillImportHd", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "PurchaseBillType", CmbPurBillType.Text);
                    if (strmaxdate.ToString() != "")
                    TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                }
               
                
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                if (MdlAuto.AccSerialNo == 0)
                {
                    _intIncNo = SW.SWGetMaxCodeFour("Tbl_PurBillImportHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "PurchaseBillType", CmbPurBillType.Text);
                }
                else if (MdlAuto.AccSerialNo == 1)
                {
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurBillImportHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "PurchaseBillType", CmbPurBillType.Text);
                }
                TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());


            }
        }
        private void CodeGennew()
        {
            if (TxtVoucherDate.Text != "")
            {
                if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                {

                    if (CmbPurBillType.Text == "Purchase")
                    {
                        FlagG = "PVI";
                    }
                    else if (CmbPurBillType.Text == "Asset")
                    {
                        FlagG = "AVI";
                    }
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeFour("Tbl_PurBillImportHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "PurchaseBillType", CmbPurBillType.Text);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurBillImportHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "PurchaseBillType", CmbPurBillType.Text);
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


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SuppPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    DisplayDtSupplier(FrmView.listvar);
                    break;

                case "SubConPo":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    break;
                //case "Attachment":
                   
                //    int RowCount = grdAttachement.RowCount;
                //    if ((grdAttachement.CurrentCell.RowIndex + 1) == RowCount)
                //    {
                //        RowCount = grdAttachement.RowCount;
                //        grdAttachement.Rows.Add();
                //        grdAttachement.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                //        grdAttachement.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                //        grdAttachement.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                //        grdAttachement.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                //        grdAttachement.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                //      }
                //    break;

                case "GSTTax":
                  int  RowCountG = GrdBill.RowCount;
                  if ((GrdBill.CurrentCell.RowIndex + 1) == RowCountG)
                    {
                        GrdBill.Rows[RowCountG - 1].Cells[13].Value = FrmView.listvar;
                        GrdBill.Rows[RowCountG - 1].Cells[14].Value = FrmView.ListSubVar1;
                        GrdBill.Rows[RowCountG - 1].Cells[15].Value = SW.SWGet_Name("SPercentage6", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);

                        GrdBill.Rows[RowCountG - 1].Cells[19].Value = SW.SWGet_Name("SPercentage3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCountG - 1].Cells[21].Value = SW.SWGet_Name("SPercentage5", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCountG - 1].Cells[24].Value = SW.SWGet_Name("AccCode6", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCountG - 1].Cells[25].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.Rows[RowCountG - 1].Cells[26].Value = SW.SWGet_Name("AccCode5", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                    }
                    else
                    {
                        GrdBill.CurrentRow.Cells[13].Value = FrmView.listvar;
                        GrdBill.CurrentRow.Cells[14].Value = FrmView.ListSubVar1;
                        GrdBill.CurrentRow.Cells[15].Value = SW.SWGet_Name("SPercentage6", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells[19].Value = SW.SWGet_Name("SPercentage3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells[21].Value = SW.SWGet_Name("SPercentage5", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells[24].Value = SW.SWGet_Name("AccCode6", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells[25].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        GrdBill.CurrentRow.Cells[26].Value = SW.SWGet_Name("AccCode5", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                    
                    }
                    break;
                case "Account":

                    int RowCount = GrdAccount.RowCount;
                    if ((GrdAccount.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = GrdAccount.RowCount;
                        GrdAccount.Rows.Add();
                        GrdAccount.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                        GrdAccount.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                        GrdAccount.Rows[RowCount - 1].Cells[3].Value = "0.00";
                        GrdAccount.Rows[RowCount - 1].Cells[4].Value = "0.00";
                        GrdAccount.Rows[RowCount - 1].Cells[3].Selected = true;
                        GrdAccount.CurrentCell = GrdAccount.Rows[RowCount - 1].Cells[3];
                    }
                    else
                    {
                        GrdAccount.CurrentRow.Cells[1].Value = FrmView.listvar;
                        GrdAccount.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                        GrdAccount.CurrentRow.Cells[3].Value = "0.00";
                        GrdAccount.CurrentRow.Cells[4].Value = "0.00";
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
                    if (CmbPurBillType.Text == "")
                    {
                        CmbPurBillType.Text = "Purchase";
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




                case "ExciseTax":
                    txtEDDesCode.Text = FrmView.listvar;
                    txtEdDesName.Text = FrmView.ListSubVar;
                    dt = BL.SelectPurDetailsImport(txtEDDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "","","","","");
                    if (dt.Rows.Count > 0)
                    {
                        
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtCustdutyper.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtCusDutyLedgerCode.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtCustDutyLedgerName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            txtCVDPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtCVDLedCode.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtCVDLedgerName.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            txtCusCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtCusCessLedgerCode.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtCusCessLedgerName.Text = dt.Rows[0]["SDescription3"].ToString();
                        }

                        if (dt.Rows[0]["SPercentage4"].ToString() != "")
                        {
                            txtCusShPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage4"].ToString()).ToString();
                            txtCusShCessLedCode.Text = dt.Rows[0]["AccCode4"].ToString();
                            txtCusShCessLedName.Text = dt.Rows[0]["SDescription4"].ToString();
                        }

                        if (dt.Rows[0]["SPercentage5"].ToString() != "")
                        {
                            txtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage5"].ToString()).ToString();
                            txtCessLedCode.Text = dt.Rows[0]["AccCode5"].ToString();
                            txtCessLedName.Text = dt.Rows[0]["SDescription5"].ToString();
                        }

                        if (dt.Rows[0]["SPercentage6"].ToString() != "")
                        {
                            txtShPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage6"].ToString()).ToString();
                            txtSHCessLedCode.Text = dt.Rows[0]["AccCode6"].ToString();
                            txtSHCessLedName.Text = dt.Rows[0]["SDescription6"].ToString();
                        }

                        if (dt.Rows[0]["SPercentage7"].ToString() != "")
                        {
                            txtAdddutyper.Text = Convert.ToDouble(dt.Rows[0]["SPercentage7"].ToString()).ToString();
                            txtAddDutyLedCode.Text = dt.Rows[0]["AccCode7"].ToString();
                            txtAddDutyLedName.Text = dt.Rows[0]["SDescription7"].ToString();
                        }
                        CalculateNetTotal();
                        //if (StrAction == "Save")
                        {
                            DisplayPendingBills();
                        }
                        SubTotal();
                    }

                    break;

                case "SLocation":
                    txtSLocationCode.Text = FrmView.listvar;
                    txtSLocationName.Text = FrmView.ListSubVar;
                    break;

                case "SAccountCode":
                    TxtsAcccode.Text = FrmView.listvar;
                    txtsAccname.Text = FrmView.ListSubVar;
                    break;

                case "SPartyCode":
                    TxtSPartyCode.Text = FrmView.listvar;
                    TxtSPartyName.Text = FrmView.ListSubVar;
                    break;
                    
                case "Attachment":

                     RowCount = grdAttachement.RowCount;
                    if ((grdAttachement.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = grdAttachement.RowCount;
                        grdAttachement.Rows.Add();
                        grdAttachement.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                        grdAttachement.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                        grdAttachement.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                        grdAttachement.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                        grdAttachement.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                      }
                    break;

                case "SBillNo":
                    TxtSBillNo.Text = FrmView.listvar;
                    break;

                case "SRefNo":
                    TxtSRefNo.Text = FrmView.listvar;
                    break;

                case "SVoucherNo":
                    TxtSVocherNo.Text = FrmView.listvar;
                    break;
            }
        }



        private void InsertTable(String FlagType)
        {

            if (StrAction == "Save")
            {
                if (CmbPurBillType.Text == "Purchase")
                {
                    FlagG = "PVI";
                }
                else if (CmbPurBillType.Text == "Asset")
                {
                    FlagG = "AVI";
                }
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                if (MdlAuto.AccSerialNo == 0)
                {
                    _intIncNo = SW.SWGetMaxCodeFour("Tbl_PurBillImportHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "PurchaseBillType", CmbPurBillType.Text);
                }
                else if (MdlAuto.AccSerialNo == 1)
                {
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_PurBillImportHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "PurchaseBillType", CmbPurBillType.Text);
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
                String strLabour;
                if (Convert.ToString(GrdGRN.Rows[i].Cells[13].Value) == "True")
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
                    DRow["ChkInKgs"] = strLabour;
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

            }


            DataTable DtData4 = new DataTable();

            DtData4.Columns.Add(new DataColumn("PurchaseNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VoucherDate", typeof(string)));
            DtData4.Columns.Add(new DataColumn("PartyCode", typeof(string)));
            DtData4.Columns.Add(new DataColumn("PartyName", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VoucherAmount", typeof(string)));
            DtData4.Columns.Add(new DataColumn("MaterialCost", typeof(string)));
            DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataRow DRow4 = null;
            for (int i = 0; i < grdAttachement.RowCount - 1; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["PurchaseNo"] = Convert.ToString(com);
                DRow4["VoucherNo"] = Convert.ToString(grdAttachement.Rows[i].Cells[0].Value);
                DRow4["VoucherDate"] = Convert.ToString(grdAttachement.Rows[i].Cells[1].Value);
                DRow4["PartyCode"] = Convert.ToString(grdAttachement.Rows[i].Cells[2].Value);
                DRow4["PartyName"] = Convert.ToString(grdAttachement.Rows[i].Cells[3].Value);
                DRow4["VoucherAmount"] = Convert.ToString(grdAttachement.Rows[i].Cells[4].Value);
                DRow4["MaterialCost"] = Convert.ToString(grdAttachement.Rows[i].Cells[5].Value);
                DRow4["SlNo"] = Convert.ToInt32(i + 1);
                DtData4.Rows.Add(DRow4);
            }

            DtAllocate6 = DtData4;



            DtData2.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RateDiff", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Freight", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Insurance", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AccRate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AccAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceRate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ServiceAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("INRRate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CustomDutyPer", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CustomDutyAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EduCessAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("HEduCessAmount", typeof(string)));           
            DtData2.Columns.Add(new DataColumn("AccountLedger", typeof(string)));
            DtData2.Columns.Add(new DataColumn("GSTPercentage", typeof(string))); 
            DtData2.Columns.Add(new DataColumn("IGSTPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("IGSTAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CessPercentage", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CessAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CustomDutyLedgerCode", typeof(string)));   
            DtData2.Columns.Add(new DataColumn("IGSTLedgerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CessLedgerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("LandingCost", typeof(string)));
            DtData2.Columns.Add(new DataColumn("LandingAmount", typeof(string)));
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
                DRow2["RateDiff"] = Convert.ToString(GrdBill.Rows[i].Cells[4].Value);
                DRow2["Amount"] = Convert.ToString(GrdBill.Rows[i].Cells[5].Value);


                DRow2["Freight"]= Convert.ToString(GrdBill.Rows[i].Cells[6].Value);
                DRow2["Insurance"] = Convert.ToString(GrdBill.Rows[i].Cells[7].Value);

                DRow2["AccRate"] = Convert.ToString(GrdBill.Rows[i].Cells[8].Value);
                DRow2["AccAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[9].Value);
                DRow2["ServiceRate"] = Convert.ToString(GrdBill.Rows[i].Cells[10].Value);
                DRow2["ServiceAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[11].Value);
                DRow2["INRRate"] = Convert.ToString(GrdBill.Rows[i].Cells[12].Value);
                DRow2["AccountLedger"] = Convert.ToString(GrdBill.Rows[i].Cells[13].Value);
                DRow2["GSTPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells[14].Value);
                DRow2["CustomDutyPer"] = Convert.ToString(GrdBill.Rows[i].Cells[15].Value);
                DRow2["CustomDutyAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[16].Value);
               
                DRow2["EduCessAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[17].Value);
                DRow2["HEduCessAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[18].Value);
                DRow2["IGSTPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells[19].Value);
                DRow2["IGSTAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[20].Value);
                DRow2["CessPercentage"] = Convert.ToString(GrdBill.Rows[i].Cells[21].Value);
                DRow2["CessAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[22].Value);
                DRow2["NetAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[23].Value);
                DRow2["CustomDutyLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells[24].Value);
                DRow2["IGSTLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells[25].Value);
                DRow2["CessLedgerCode"] = Convert.ToString(GrdBill.Rows[i].Cells[26].Value);
                DRow2["LandingCost"] = Convert.ToString(GrdBill.Rows[i].Cells[27].Value);
                DRow2["LandingAmount"] = Convert.ToString(GrdBill.Rows[i].Cells[28].Value);              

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


            int Flag = 0;
            DtData5.Rows.Clear();
            DataRow DRow5 = null;
            for (int i = 0; i < GrdBillDetails.RowCount - 1; i++)
            {
                if (Convert.ToBoolean(GrdBillDetails.Rows[i].Cells[4].Value) == true)
                {
                    DRow5 = DtData5.NewRow();
                    DRow5["VoucherNo"] = Convert.ToString(com);
                    DRow5["PaymentNo"] = Convert.ToString(GrdBillDetails.Rows[i].Cells[0].Value);
                    DRow5["PaymentDate"] = Convert.ToString(GrdBillDetails.Rows[i].Cells[1].Value);
                    DRow5["ReffNo"] = Convert.ToString(GrdBillDetails.Rows[i].Cells[2].Value);
                    DRow5["ReffDate"] = Convert.ToString(GrdBillDetails.Rows[i].Cells[3].Value);
                    DRow5["Amount"] = Convert.ToString(GrdBillDetails.Rows[i].Cells[4].Value);

                    if (Convert.ToBoolean(GrdBillDetails.Rows[i].Cells[5].Value) == true)
                    {
                        Flag = 1;
                    }
                    else
                    {
                        Flag = 0;
                    }
                    DRow5["Flag"] = Flag.ToString();
                    //int count = DtData5.Rows.Count;
                    DRow5["SlNo"] = Convert.ToInt32(i + 1);
                    //if (Flag != 0)
                    //{
                        DtData5.Rows.Add(DRow5);
                        DtAllocate5 = DtData5;

                  //  }
                }
            }
            DtAllocate5 = DtData5;


            String RndAmt, RndTax, RndEd, RndTdsTax, ServiceBased;

            if (ChkRndAmt.Checked == true)
            {
                RndAmt = "1";
            }
            else
            {
                RndAmt = "0";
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

            if (chkEdEligible.Checked == true)
            {
                EdIncluded = "1";
            }
            else
            {
                EdIncluded = "0";
            }

            #region GAC TRANSACTION


            DataTable DeleteDtData = new DataTable();
            DeleteDtData = BL.SelectGACTransaction(com.ToString(), "IPB", "Delete");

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
                            if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "TO")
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
                        dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "IPB", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }
                    if (ByTo == "TO")
                    {
                        dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "IPB", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "0", salHead, "", "", "Insert", "");

                    }

                }
            }
            else
            {
                DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "IPB", "Delete");
            }
            #endregion
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                dt = BL.InsertPurchesBillImport_GST(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, CmbGRN.Text, CmbPurBillType.Text, CmbPartyType.Text, TxtPartyCode.Text, TxtPartyName.Text, TxtBillNo.Text, TxtBillDate.Text,
                TxtBillAmt.Text, txtBillDiffAmt.Text, txtEDDesCode.Text, txtEdDesName.Text, txtCustdutyper.Text, txtCusDutyAmt.Text, txtCusCessPer.Text, txtCusCessAmt.Text, txtCusShPer.Text, txtCusShAmt.Text, txtCVDPer.Text, txtCVDAmount.Text,
                txtCessPer.Text, txtCessAmt.Text, txtShPer.Text, txtShAmt.Text, txtAdddutyper.Text, txtAdddutyAmt.Text, CmbPurBillType.Text, TxtGrandTot.Text, TxtNetTot.Text, TxtRndAmt.Text, RndAmt, TxtNarration.Text,
                TxtVoucherNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtSubTotal.Text,
                DtAllocate, DtAllocate1, DtAllocate2, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, TxtLocationCode.Text, DtAllocate3,
                txtCusDutyLedgerCode.Text, txtCustDutyLedgerName.Text, txtCVDLedCode.Text, txtCVDLedgerName.Text, txtCusCessLedgerCode.Text, txtCusCessLedgerName.Text,
                txtCusShCessLedCode.Text, txtCusShCessLedName.Text, txtCessLedCode.Text, txtCessLedName.Text, txtSHCessLedCode.Text, txtSHCessLedName.Text, txtAddDutyLedCode.Text,
                txtAddDutyLedName.Text, EdIncluded, DtAllocate5, txtCurrencyValue.Text, TxtShipmentNo.Text, TxtShipDate.Text, cboRoundOff.Text, txtRoundOff.Text, DtAllocate6, DtAllocateBills);
            }

            

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                MessageBox.Show("" + dt.Rows[0][0].ToString() + " ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                Digit();
                GrdGRN.Rows.Clear();
                GrdBill.Rows.Clear();
                GrdAccount.Rows.Clear();
                GrdBillDetails.Rows.Clear();
                grdAttachement.Rows.Clear();
                DtData4.Rows.Clear();
                DTP1.Enabled = true;
                chkEdEligible.Checked = true;
                ChkRndAmt.Checked = true;
                txtTotalQty.Clear();
                txtTotAccValue.Clear();
                TxtTotalDebit.Clear();
                TxtTotalCredit.Clear();
                TxtRndAmt.Clear();
                TxtNetTot.Clear();
                TxtAmount.Clear();
                TxtmatCost.Clear();
                txtTotalSerValue.Clear();
                DtAllocateBills.Rows.Clear();
                GrdSupplierPayment.Rows.Clear();
                if (CmbPurBillType.Text == "")
                {
                    CmbPurBillType.Text = "Purchase";
                }
                if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView Report2 = new FrmRptView("Reports//PurchesBillimport.rpt", ("({Tbl_PurBillImporthd.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                    Report2.Show();
                }
                
                //TxtVoucherNo.Focus();
                SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                TxtLocationCode.Focus();
                

            }
            else
            {
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "IPB", "ROLLBACK");
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }



        private void Digit()
        {

            if (txtCustdutyper.Text == "") txtCustdutyper.Text = "0.00";
            if (txtCusDutyAmt.Text == "") txtCusDutyAmt.Text = "0.00";

            if (txtCVDPer.Text == "") txtCVDPer.Text = "0.00";
            if (txtCVDAmount.Text == "") txtCVDAmount.Text = "0.00";

            if (txtCusCessPer.Text == "") txtCusCessPer.Text = "0.00";
            if (txtCusCessAmt.Text == "") txtCusCessAmt.Text = "0.00";

            if (txtCusShPer.Text == "") txtCusShPer.Text = "0.00";
            if (txtCusShAmt.Text == "") txtCusShAmt.Text = "0.00";


            if (txtCessPer.Text == "") txtCessPer.Text = "0.00";
            if (txtCessAmt.Text == "") txtCessAmt.Text = "0.00";

            if (txtShPer.Text == "") txtShPer.Text = "0.00";
            if (txtShAmt.Text == "") txtShAmt.Text = "0.00";


            if (txtAdddutyper.Text == "") txtAdddutyper.Text = "0.00";
            if (txtAdddutyAmt.Text == "") txtAdddutyAmt.Text = "0.00";
            if (txtTotAccValue.Text == "") txtTotAccValue.Text = "0.00";

            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
            if (TxtRndAmt.Text == "") TxtRndAmt.Text = "0.00";
            if (TxtGrandTot.Text == "") TxtGrandTot.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (txtTotalSerValue.Text == "") txtTotalSerValue.Text = "0.00";
            if (txtRoundOff.Text == "") txtRoundOff.Text = "0.00";
            if (TxtTaxTotal.Text == "") TxtTaxTotal.Text = "0.00";
                        
        }



        public void Zero()
        {

            TxtGrandTot.Text = "0.00";
            TxtNetTot.Text = "0.00";
            TxtRndAmt.Text = "0.00";

            txtBillDiffAmt.Text = "0.00";
            TxtBillAmt.Text = "0.00";
            TxtSCAmt.Text = "0.00";
            TxtOcAmt.Text = "0.00";

            TxtTotalCredit.Text = "0.00";
            TxtTotalDebit.Text = "0.00";

            txtCVDPer.Text = "0.00";
            txtCVDAmount.Text = "0.00";


            txtCusDutyAmt.Text = "0.00";
            txtCustdutyper.Text = "0.00";


            txtCessPer.Text = "0.00";
            txtCessAmt.Text = "0.00";

            txtShPer.Text = "0.00";
            txtShAmt.Text = "0.00";


            txtAdddutyAmt.Text = "0.00";
            txtAdddutyper.Text = "0.00";


            txtAdddutyAmt.Text = "0.00";
            txtAdddutyper.Text = "0.00";

        }



        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SuppPo":
                    SW.SWComSearch("Select distinct a.PartyCode,a.PartyName From Tbl_VendorHd as a,Tbl_account as b  where a.PartyCode=b.AccCode and   isnull(inactivestatus,0)=0 ", "SuppPo", "a.PartyCode", "a.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SubConPo":
                    SW.SWComSearch("Select distinct a.PartyCode,a.PartyName From Tbl_VendorHd as a,Tbl_account as b  where a.PartyCode=b.AccCode and   isnull(inactivestatus,0)=0 ", "SubConPo", "a.PartyCode", "a.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "PurchBill":
                    SW.SWComSearch("select VoucherNo,VoucherDate,PartyCode,PartyName From Tbl_PurBillImportHd where AccountYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "PurchBill", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PartyCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Material":
                    SW.SWComSearch("select ItemCode,ItemName,UOM From Tbl_ItemHd", "Material", "ItemCode", "ItemName", this, "", "Material Code", "Material Name", "Desc", "Uom", "Uom", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Party":
                    SW.SWComSearch("select distinct PartyCode,PartyName From Tbl_PurBillImportHd", "Party", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Account":
                    SW.SWComSearch("select distinct c.AccCode,c.AccName from Tbl_LedgerMappingHd a join Tbl_LedgerMappingDt b on a.LocationCode=b.LocationAccess join Tbl_Account c on b.AccCode=c.AccCode where c.AccYear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0  and a.LocationCode='" + TxtLocationCode.Text + "'", "Account", "c.AccCode", "c.AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");    
                //SW.SWComSearch("select distinct AccCode,AccName From Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "'", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location":
                    String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                    SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                       
                    break;
                case "CostCenter":
                    SW.SWComSearch("select distinct CostCenterCode,CostCenterName from Tbl_CostCenter", "CostCenter", "CostCenterCode", "CostCenterName", this, "", "CostCenter Code", "CostCenter Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ExciseTax":
                    SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0004' and Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                case "Attachment":
                    //SW.SWComSearch("select a.VoucherNo,a.VoucherDate,a.PartyCode,b.AccName,a.RoundAmount from Tbl_ExpenseJournalHt a join Tbl_Account b on a.PartyCode=b.AccCode and a.PartyCode='" + TxtPartyCode.Text + "'", "Attachment", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "a.PartyCode", "Party Code", "b.AccName", "Party Name", "a.RoundAmount", "Voucher Amount", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select a.VoucherNo,a.VoucherDate,a.PartyCode,b.AccName,Sum(d.BillAmount) as BillAmount from Tbl_ExpenseJournalHt a join Tbl_Account b on a.PartyCode=b.AccCode join tbl_ExpenseBillDt d on a.VoucherNo= d.VoucherNo left join Tbl_GrdAttachement c on a.VoucherNo= c.VoucherNo where c.VoucherNo is null and   isnull(inactivestatus,0)=0 and d. BillNo not like 'TDS%' and b.AccYear='" + MdlAuto.StrAccYear + "' group by a.VoucherNo,a.VoucherDate,a.PartyCode,b.AccName", "Attachment", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "a.PartyCode", "Party Code", "b.AccName", "Party Name", "d.BillAmount", "Voucher Amount", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select a.VoucherNo,a.VoucherDate,a.PartyCode,b.AccName,a.RoundAmount from Tbl_ExpenseJournalHt a join Tbl_Account b on a.PartyCode=b.AccCode left join Tbl_GrdAttachement c on a.VoucherNo= c.VoucherNo where c.VoucherNo is null  ", "Attachment", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "a.PartyCode", "Party Code", "b.AccName", "Party Name", "a.RoundAmount", "Voucher Amount", "", "", "", "", "", 0, "");
                    break;
                
                case "SLocation":

                        string str = "select distinct a.LocationCode,d.LocationName from Tbl_PurBillImportHd a join Tbl_PurBillAccountImportDt b on a.VoucherNo=b.VoucherNo left join Tbl_PurBillRefImport c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str = str + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSRefNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "c.ReffNo=" + "'" + TxtSRefNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtsAcccode.Text != "")
                        {
                            str = str + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str, "SLocation", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "SVoucherNo":
                        string str1 = "select distinct a.VoucherNo,a.VoucherDate from Tbl_PurBillImportHd a join Tbl_PurBillAccountImportDt b on a.VoucherNo=b.VoucherNo left join Tbl_PurBillRefImport c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSRefNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "c.ReffNo=" + "'" + TxtSRefNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtsAcccode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str1, "SVoucherNo", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                case "SPartyCode":

                        string str2 = "select distinct a.PartyCode,a.PartyName from Tbl_PurBillImportHd a join Tbl_PurBillAccountImportDt b on a.VoucherNo=b.VoucherNo left join Tbl_PurBillRefImport c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSRefNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "c.ReffNo=" + "'" + TxtSRefNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtsAcccode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str2, "SPartyCode", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "SBillNo":

                        string str3 = "select distinct a.BillNo,a.BillDate from Tbl_PurBillImportHd a join Tbl_PurBillAccountImportDt b on a.VoucherNo=b.VoucherNo left join Tbl_PurBillRefImport c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSRefNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "c.ReffNo=" + "'" + TxtSRefNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtsAcccode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }

                        SW.SWComSearch(str3, "SBillNo", "a.BillNo", "d.LocationName", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "SAccountCode":

                        string str4 = "select distinct b.AccountCode,b.AccountName from Tbl_PurBillImportHd a join Tbl_PurBillAccountImportDt b on a.VoucherNo=b.VoucherNo left join Tbl_PurBillRefImport c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSRefNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "c.ReffNo=" + "'" + TxtSRefNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(str4, "SAccountCode", "b.AccountCode", "b.AccountName", this, "where", "Account Code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "SRefNo":

                        string str5 = "select distinct c.ReffNo,c.ReffDate from Tbl_PurBillImportHd a join Tbl_PurBillAccountImportDt b on a.VoucherNo=b.VoucherNo left join Tbl_PurBillRefImport c on a.VoucherNo=c.VoucherNo join Tbl_Location d on a.LocationCode=d.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str5 = str5 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str5 = str5 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtsAcccode.Text != "")
                        {
                            str5 = str5 + "and" + " " + "b.AccountCode=" + "'" + TxtsAcccode.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str5 = str5 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            str5 = str5 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(str5, "SRefNo", "c.ReffNo", "c.ReffDate", this, "where", "ReffNo", "Reff Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                case "GSTTax":
                        SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='GST'", "GSTTax", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

            }
        }

        public void DisplayDtSupplier(String SuppCode)
        {
            if (CmbGRN.Text == "With GRN")
            {
                String com;
                com = TxtPartyCode.Text;
                
                DataTable DT = new DataTable();

                DT = BL.SelectPurDetailsImport(TxtPartyCode.Text,"GrnDetails",TxtAccountYear.Text, "", "",TxtLocationCode.Text,"","","","");
           

                if (DT.Rows.Count>0)
                {
                    GrdGRN.Rows.Clear();

                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdGRN.Rows.Add();
                        GrdGRN.Rows[i].Cells[1].Value = DT.Rows[i]["GRNNo"].ToString();
                        GrdGRN.Rows[i].Cells[2].Value = DT.Rows[i]["DcNo"].ToString();
                        if (Convert.ToString(DT.Rows[i]["DcDate"]) == "")
                        {
                            GrdGRN.Rows[i].Cells[3].Value = "";
                        }
                        else
                        {
                            GrdGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DT.Rows[i]["DcDate"]).ToString("dd/MM/yyyy");
                        }


                        if (DT.Rows[i]["DcNo"].ToString() == "")
                        {
                            GrdGRN.Rows[i].Cells[2].Value = SW.SWGet_Name("BillNo", "Tbl_SupGrnHd", "GrnNo", DT.Rows[i]["GRNNo"].ToString());
                            GrdGRN.Rows[i].Cells[3].Value = SW.SWGet_Name("BillDate", "Tbl_SupGrnHd", "GrnNo", DT.Rows[i]["GRNNo"].ToString());
                        }


                        GrdGRN.Rows[i].Cells[6].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdGRN.Rows[i].Cells[7].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdGRN.Rows[i].Cells[8].Value = DT.Rows[i]["ReceivedQty"].ToString();
                        GrdGRN.Rows[i].Cells[9].Value = DT.Rows[i]["UOM"].ToString();
                        GrdGRN.Rows[i].Cells[10].Value = DT.Rows[i]["Rate"].ToString();
                        GrdGRN.Rows[i].Cells[11].Value = DT.Rows[i]["PoNo"].ToString();

                        CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                        if (CurrencyValue == "Yes")
                        {
                            String Potype = SW.SWGet_Name("CurrencyCode", "Tbl_POSupplierHd", "PoNo", DT.Rows[i]["PoNo"].ToString());
                            txtCurrencyValue.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", Potype, "", "", "", "");
                            txtCurrencyValue.ReadOnly = true;
                        }
                        if (DT.Rows[i]["Labour"].ToString() == "0.00")
                        {
                            GrdGRN.Rows[i].Cells[13].Value = false;
                        }
                        else
                        {
                            GrdGRN.Rows[i].Cells[13].Value = true;
                        }

                    }
                }
                 


            }

        }

        private void txtEdDesName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void txtEdDesName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    if (GrdBill.CurrentCell.ColumnIndex == 14)
                    {
                        Callsearch("GSTTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void GrdBill_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbGRN.Text == "Without GRN")
                {
                    if (GrdBill.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                        FrmV.Show(this);
                    }
                }
                if (GrdBill.CurrentCell.ColumnIndex == 14)
                {
                    Callsearch("GSTTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                if (CmbGRN.Text == "Without GRN")
                {
                    GrdBill.CurrentRow.Cells[0].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[1].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[2].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[3].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[4].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[5].ReadOnly = false;

                    GrdBill.CurrentRow.Cells[8].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[9].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[10].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[11].ReadOnly = false;


                }
                else
                {
                    GrdBill.CurrentRow.Cells[0].ReadOnly = true;
                    GrdBill.CurrentRow.Cells[1].ReadOnly = true;
                    GrdBill.CurrentRow.Cells[2].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[3].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[4].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[5].ReadOnly = true;

                    GrdBill.CurrentRow.Cells[8].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[9].ReadOnly = true;
                    GrdBill.CurrentRow.Cells[10].ReadOnly = false;
                    GrdBill.CurrentRow.Cells[11].ReadOnly = true;

                }
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
                {
                    GridCalculate();
                    SubTotal();
                }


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
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
                {
                    GridCalculate();
                    SubTotal();
                }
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
            Double _GridAmount, GrdEdAmt, LandingCost,LandingAmt;
            Double _Qty, _Rate, _Amount, _TotAmt, TotAccessableAmt, TotSerAmt, AccessableRate, SerRate, AccessableAmt, TotSerTaxAmt, _RateDiff, TotalQty = 0;
            _TotAmt = 0; TotAccessableAmt = 0; TotSerAmt = 0; GrdEdAmt = 0; _RateDiff = 0; LandingCost = 0.00; LandingAmt = 0.00;
            TotSerTaxAmt = 0;
            Double DisPer = 0, EdPer = 0, CessPer = 0, ShPer = 0, TaxPer = 0, InrRate = 0, CurrencyValue = 0.0000,Rate=0.0000;
            String VatType = "";
            double Freight = 0, TotalFreight = 0, Insurance = 0, TotalInsurance = 0;

            if (txtCurrencyValue.Text == "") txtCurrencyValue.Text = "0.00000";
            CurrencyValue = Convert.ToDouble(txtCurrencyValue.Text);
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value);
                InrRate = Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value);

                if (CmbPurBillType.Text == "Import" && CurrencyValue > 0)
                {
                    _Rate = CurrencyValue * InrRate;
                }
                else
                {
                    _Rate = Convert.ToDouble(GrdBill.Rows[i].Cells[3].Value);
                }


                GrdBill.Rows[i].Cells[3].Value = _Rate.ToString();
                //GrdBill.Rows[i].Cells[6].Value = _Rate.ToString();
                //GrdBill.Rows[i].Cells[8].Value = _Rate.ToString();

                _RateDiff = Convert.ToDouble(GrdBill.Rows[i].Cells[4].Value);
                //_Amount = Convert.ToDouble(_Qty * (_Rate + _RateDiff));

                if (CmbGRN.Text == "Without GRN")
                {
                    _Amount = CurrencyValue > 0 ? Convert.ToDouble(_Qty * ((_Rate + _RateDiff) * CurrencyValue)) : Convert.ToDouble(_Qty * (_Rate + _RateDiff));
                }
                else
                {
                    _Amount = Convert.ToDouble(_Qty * (_Rate + _RateDiff));
                }
                GrdBill.Rows[i].Cells[5].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[5].Value);
                _TotAmt = _TotAmt + _GridAmount;
                
                Freight = Convert.ToDouble(string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells[6].Value)) ? "0.00":Convert.ToString(GrdBill.Rows[i].Cells[6].Value));
                Insurance = Convert.ToDouble(string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells[7].Value)) ? "0.00":Convert.ToString(GrdBill.Rows[i].Cells[7].Value));

                AccessableRate = Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value);

                GrdBill.Rows[i].Cells[9].Value = Convert.ToDouble(_Qty * AccessableRate) + Freight + Insurance;

                SerRate = Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value);

                GrdBill.Rows[i].Cells[11].Value = Convert.ToDouble(_Qty * SerRate);

                LandingCost = Convert.ToDouble(GrdBill.Rows[i].Cells[27].Value);
                LandingAmt = Convert.ToDouble(_Qty * LandingCost);
                GrdBill.Rows[i].Cells[28].Value = LandingAmt.ToString();
                AccessableAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value);
                TotAccessableAmt = TotAccessableAmt + AccessableAmt;
                TotSerAmt = TotSerAmt + Convert.ToDouble(GrdBill.Rows[i].Cells[11].Value);
                TotalQty = TotalQty + Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value);
                TotalFreight = TotalFreight + Freight;
                TotalInsurance = TotalInsurance + Insurance;
            }

            TotSerTaxAmt = TotSerAmt;
            TotSerTaxAmt = GrdEdAmt;


            txtTotAccValue.Text = TotAccessableAmt.ToString();
            txtTotalSerValue.Text = _TotAmt.ToString();

            TxtGrandTot.Text = _TotAmt.ToString();
            TxtNetTot.Text = _TotAmt.ToString();
            txtTotalQty.Text = TotalQty.ToString();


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


        private void GridCalculateNetTotal()
        {
            if (StrAction != "View")
            {
                Digit();
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();

                Double NetAmt;

                NetAmt = Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(TxtTaxTotal.Text) + Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + +Convert.ToDouble(txtAdddutyAmt.Text);

                TxtNetTot.Text = NetAmt.ToString();
                TxtRndAmt.Text = NetAmt.ToString();



            }
        }

        private void CalculateNetTotal()
        {
            Double NetAmt = 0.00;
            if (StrAction != "View")
            {
                Digit();


                if (Convert.ToDouble(TxtGrandTot.Text) > 0)
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();

                    if (txtCustdutyper.Text != "0.00")
                    {
                        float SerTaxper = float.Parse(txtCustdutyper.Text);
                        Double SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtTotAccValue.Text)) / 100);
                        txtCusDutyAmt.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                    }


                    if (txtCVDPer.Text != "0.00")
                    {
                        float CVDPer = float.Parse(txtCVDPer.Text);
                        Double CVDAmt = CVDPer * ((Convert.ToDouble(txtTotAccValue.Text) + Convert.ToDouble(txtCusDutyAmt.Text)) / 100);
                        txtCVDAmount.Text = STCOM.STRndFormatNo(CVDAmt, 0).ToString();
                    }

                    if (txtCusCessPer.Text != "0.00")
                    {
                        float CustCess = float.Parse(txtCusCessPer.Text);
                        Double CustCessAmt = CustCess * ((Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text)) / 100);
                        txtCusCessAmt.Text = STCOM.STRndFormatNo(CustCessAmt, 0).ToString();
                    }

                    if (txtCusShPer.Text != "0.00")
                    {
                        float CustShCess = float.Parse(txtCusShPer.Text);
                        Double CustShCessAmt = CustShCess * ((Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text)) / 100);
                        txtCusShAmt.Text = STCOM.STRndFormatNo(CustShCessAmt, 0).ToString();
                    }


                    if (txtCessPer.Text != "0.00")
                    {
                        float Cessper = float.Parse(txtCessPer.Text);
                        Double CessAmount = Cessper * ((Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text)) / 100);
                        txtCessAmt.Text = STCOM.STRndFormatNo(CessAmount, 0).ToString();
                    }


                    if (txtShPer.Text != "0.00")
                    {
                        float ShCessper = float.Parse(txtShPer.Text);
                        Double ShCessAmt = ShCessper * ((Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text)) / 100);
                        txtShAmt.Text = STCOM.STRndFormatNo(ShCessAmt, 0).ToString();
                    }


                    if (txtAdddutyper.Text != "0.00")
                    {
                        float AddDutyPer = float.Parse(txtAdddutyper.Text);
                        Double AddDutyAmt = AddDutyPer * ((Convert.ToDouble(txtTotAccValue.Text) + Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text)) / 100);
                       // Double AddDutyAmt = AddDutyPer * ((Convert.ToDouble(txtTotAccValue.Text) + Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text)) / 100);
                        txtAdddutyAmt.Text = STCOM.STRndFormatNo(AddDutyAmt, 0).ToString();
                    }


                    NetAmt = Convert.ToDouble(txtTotalSerValue.Text)+Convert.ToDouble(TxtTaxTotal.Text) + Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + Convert.ToDouble(txtAdddutyAmt.Text);
                    TxtNetTot.Text = NetAmt.ToString();

                    //if (ChkRndAmt.Checked == true)
                    //{
                    //    TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    //}
                    //else
                    //{
                    //  TxtRndAmt.Text = NetAmt.ToString();
                    //}
                    double rndamt = 0.0;
                    if (txtRoundOff.Text == "")
                    {
                        txtRoundOff.Text = "0.0";
                    }
                    if (cboRoundOff.Text == "+")
                    {
                        rndamt = Convert.ToDouble(TxtNetTot.Text) + Convert.ToDouble(txtRoundOff.Text);
                    }
                    else if (cboRoundOff.Text == "-")
                    {
                        rndamt = Convert.ToDouble(TxtNetTot.Text) - Convert.ToDouble(txtRoundOff.Text);
                    }
                    else
                    {
                        rndamt = NetAmt;

                    }

                    TxtRndAmt.Text = rndamt.ToString();
                }
            }


        }

        private void SubTotal()
        {
            Digit();
            Double _Amount, _GridAmount, _TotalAmt, IGST, Cess, Qty, totalqty = 0, TotIGST, TotCess, CustDuty;
            _Amount = 0.0000; _TotalAmt = 0; IGST = 0.0000; Cess = 0.0000; TotIGST = 0.0000; TotCess = 0.0000;

            
            
            DtAccountDet.Rows.Clear();
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                Qty = Convert.ToDouble(GrdBill.Rows[i].Cells[2].Value);
                _Amount = Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value);
                GrdBill.Rows[i].Cells[9].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[9].Value);
                GrdBill.Rows[i].Cells[9].Value = _GridAmount;
                _TotalAmt = _TotalAmt + _GridAmount;
                totalqty = totalqty + Qty;


                if (Convert.ToDouble(GrdBill.Rows[i].Cells[15].Value) > 0.00)
                {
                    CustDuty = Convert.ToDouble(GrdBill.Rows[i].Cells[15].Value);
                }
                else
                {
                    CustDuty = 0.00;
                }

                if (Convert.ToDouble(GrdBill.Rows[i].Cells[19].Value) > 0.00)
                {
                    IGST = Convert.ToDouble(GrdBill.Rows[i].Cells[19].Value);
                }
                else
                {
                    IGST = 0.00;
                }
                if (Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value) > 0.00)
                {
                    Cess = Convert.ToDouble(GrdBill.Rows[i].Cells[21].Value);
                }
                else
                {
                    Cess = 0.00;
                }

                //GrdBill[i + 1, 13] = GST;
                //GrdBill[i + 1, 15] = GST;
                //GrdBill[i + 1, 17] = GST1;
                GrdBill.Rows[i].Cells[16].Value = ((_Amount * CustDuty) / 100);
                GrdBill.Rows[i].Cells[17].Value = (10 * ((_Amount * CustDuty) / 100) / 100);
                GrdBill.Rows[i].Cells[18].Value = 0.00;
                //GrdBill.Rows[i].Cells[17].Value = (2 * ((_Amount * CustDuty) / 100) / 100);
                //GrdBill.Rows[i].Cells[18].Value = (1 * ((_Amount * CustDuty) / 100) / 100);
                //TotCess = (((_Amount * CustDuty) / 100) + (2 * ((_Amount * CustDuty) / 100) / 100) + (1 * ((_Amount * CustDuty) / 100) / 100));
                TotCess = (((_Amount * CustDuty) / 100) + (10 * ((_Amount * CustDuty) / 100) / 100));

                GrdBill.Rows[i].Cells[20].Value = (((TotCess + _Amount) * IGST) / 100);
                GrdBill.Rows[i].Cells[22].Value = (((TotCess+_Amount) * Cess) / 100);
                GrdBill.Rows[i].Cells[23].Value = Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[20].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value) + _GridAmount;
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

                        MainCode = Convert.ToString(GrdBill.Rows[i].Cells[13].Value);
                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells[12].Value);

                        for (int j = 0; j < 3; j++)
                        {
                            if (j == 0)
                            {
                                strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                GSTName = "IGST";
                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells[20].Value);
                            }
                            else if (j == 1)
                            {
                                strAccCode = SW.SWGet_Name("AccCode5", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                GSTName = "Cess";
                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value);
                            }
                            else
                            {
                                strAccCode = SW.SWGet_Name("AccCode6", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                GSTName = "Custom Duty";
                                amount = (Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value));

                            }
                                if (strAccCode != "" && amount > 0)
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
                

                TotIGST = TotIGST + Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value);

                //GrdBill[i + 1, 14] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 16] = (_TotalAmt * GST) / 100;
                //GrdBill[i + 1, 18] = (_TotalAmt * GST1) / 100;

                double LandCost = 0.0000, LandAmt = 0.0000, HEDuCessAmt = 0.0000,EDuCessAmt = 0.0000,CustomDuAmt = 0.0000,IGSTAmount = 0.0000,CessAmt=0.0000,BaseAmt=0.0000;

              //  double OtherAmount = (Convert.ToDouble(Convert.ToDouble(dtcal.Rows[i]["Qty"].ToString()) * Convert.ToDouble(dd.ToString())) / Convert.ToDouble(txtTotalMaterCostOtherCharges.Text)) * Convert.ToDouble(Convert.ToDouble(dtcal.Rows[i]["Qty"].ToString()));
                if (string.IsNullOrEmpty(txtTotalMaterCostOtherCharges.Text))
                {
                    txtTotalMaterCostOtherCharges.Text = "0";
                }

                double OtherAmount = (Convert.ToDouble(txtTotalMaterCostOtherCharges.Text) / Convert.ToDouble(txtTotalQty.Text)) * Qty;

                BaseAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[5].Value);
                CustomDuAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value);
                HEDuCessAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value);
                EDuCessAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value);
                IGSTAmount = Convert.ToDouble(GrdBill.Rows[i].Cells[20].Value);
                CessAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value);
                
                
              //  LandCost = ((_GridAmount + CustomDuAmt + HEDuCessAmt + EDuCessAmt + IGSTAmount+CessAmt)) / Qty;
               // LandAmt = (((_GridAmount+OtherAmount + CustomDuAmt + HEDuCessAmt + EDuCessAmt + IGSTAmount + CessAmt)) / Qty) * Qty;

                LandAmt =Math.Round((((BaseAmt + CustomDuAmt + HEDuCessAmt + EDuCessAmt + IGSTAmount + CessAmt ) - IGSTAmount) + OtherAmount),2);
                LandCost = Math.Round((LandAmt / Qty), 2);
               

                GrdBill.Rows[i].Cells[27].Value=LandCost.ToString();
                GrdBill.Rows[i].Cells[28].Value = LandAmt.ToString();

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
                    GrdTaxDetails[intCount + 1, 1] = Account.MainGroup;
                    GrdTaxDetails[intCount + 1, 2] = Account.AccCode;
                    GrdTaxDetails[intCount + 1, 3] = Account.AccName;
                    GrdTaxDetails[intCount + 1, 4] = Account.Value.ToString("0.00");
                    Tax = Tax + Convert.ToDouble(GrdTaxDetails[intCount + 1, 4]);
                    intCount = intCount + 1;
                }
            }
            TxtSubTotal.Text = (Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtTotalSerValue.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) +
                Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + Convert.ToDouble(txtAdddutyAmt.Text)).ToString();
            txtTotalQty.Text = totalqty.ToString();
            TxtTaxTotal.Text = Tax.ToString();
            CalculateNetTotal();
        }

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "" && GrdAccount.CurrentCell.ColumnIndex == 5)
                {
                    DataTable dts = new DataTable();
                    dts = BL.SelectPurDetailsImport(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "","","","","");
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
                            dt = BL.SelectPurDetailsImport("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text,"","","","");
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
                }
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
                string VocherNo = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
                String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
                dt4 = BL.SelectPurDetailsImport(VocherNo, "SelectCostCenter", "", "", "", "","","","","");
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
                        //GrdAccount.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
                        GrdAccount.CurrentRow.Cells[4].Value = txtTotalSerValue.Text;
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
                        //GrdAccount.CurrentRow.Cells[4].Value = TxtRndAmt.Text;
                        GrdAccount.CurrentRow.Cells[4].Value = txtTotalSerValue.Text;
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

        private void GrdAccount_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAccount.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void GrdAccount_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Purchase")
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
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                    if (e.RowIndex == 1)
                                    {
                                        int intRowNo = e.RowIndex;

                                        if (chkEdEligible.Checked == true || chkEdEligible.Checked == false)
                                        {

                                            if (Convert.ToDouble(txtCVDPer.Text) > 0 && Convert.ToDouble(txtCVDAmount.Text) > 0)
                                            {
                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();
                                                }

                                                if (Convert.ToDouble(txtCusDutyAmt.Text) > 0)
                                                {
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCusDutyLedgerCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtCustDutyLedgerName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtCusDutyAmt.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                }


                                                if (Convert.ToDouble(txtCusCessAmt.Text) > 0)
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                        GrdAccount.Rows.Add();
                                                    }
                                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[intRowNo].Cells[1].Value)))
                                                    {
                                                        GrdAccount.Rows.Add();
                                                        intRowNo = intRowNo + 1;
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCusCessLedgerCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtCusCessLedgerName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtCusCessAmt.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                }
                                                if (Convert.ToDouble(txtCusShAmt.Text) > 0)
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                        GrdAccount.Rows.Add();
                                                    }
                                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[intRowNo].Cells[1].Value)))
                                                    {
                                                        GrdAccount.Rows.Add();
                                                        intRowNo = intRowNo + 1;
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCusShCessLedCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtCusShCessLedName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtCusShAmt.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                                }
                                                if (Convert.ToDouble(txtCVDAmount.Text) > 0)
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                        GrdAccount.Rows.Add();
                                                    }
                                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[intRowNo].Cells[1].Value)))
                                                    {
                                                        GrdAccount.Rows.Add();
                                                        intRowNo = intRowNo + 1;
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCVDLedCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtCVDLedgerName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtCVDAmount.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                }
                                                if (Convert.ToDouble(txtCessAmt.Text) > 0)
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                        GrdAccount.Rows.Add();
                                                    }
                                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[intRowNo].Cells[1].Value)))
                                                    {
                                                        GrdAccount.Rows.Add();
                                                        intRowNo = intRowNo + 1;
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCessLedCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtCessLedName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtCessAmt.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                }

                                                if (Convert.ToDouble(txtShAmt.Text) > 0)
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                        GrdAccount.Rows.Add();
                                                    }
                                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[intRowNo].Cells[1].Value)))
                                                    {
                                                        GrdAccount.Rows.Add();
                                                        intRowNo = intRowNo + 1;
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtSHCessLedCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtSHCessLedName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtShAmt.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";

                                                }

                                                if (Convert.ToDouble(txtAdddutyAmt.Text) > 0)
                                                {
                                                    if (intRowNo != e.RowIndex)
                                                    {
                                                        GrdAccount.Rows.Add();
                                                    }
                                                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[intRowNo].Cells[1].Value)))
                                                    {
                                                        GrdAccount.Rows.Add();
                                                        intRowNo = intRowNo + 1;
                                                    }
                                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "BY";
                                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtAddDutyLedCode.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtAddDutyLedName.Text;
                                                    GrdAccount.Rows[intRowNo].Cells[3].Value = Convert.ToDouble(txtAdddutyAmt.Text);
                                                    GrdAccount.Rows[intRowNo].Cells[4].Value = "0.00";
                                                }
                                            }

                                        }


                                    }
                                }
                                else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                                {

                                    int intRowNo = e.RowIndex;
                                    //GrdAccount.Rows.Add();
                                    intRowNo = intRowNo + 1;
                                    //GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                    //GrdAccount.Rows[intRowNo].Cells[1].Value = "A00038";
                                    //GrdAccount.Rows[intRowNo].Cells[2].Value = "CUSTOMS DUTY";
                                    //GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                    //GrdAccount.Rows[intRowNo].Cells[4].Value = Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + +Convert.ToDouble(txtAdddutyAmt.Text);

                                    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = TxtPartyCode.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = TxtPartyName.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = Convert.ToDouble(txtTotalSerValue.Text);
                                    


                                    //double dblgrandtotal = 0;
                                    //dblgrandtotal = Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + +Convert.ToDouble(txtAdddutyAmt.Text);
                                    //GrdAccount.Rows[0].Cells[3].Value = dblgrandtotal.ToString();



                                }
                                else
                                {
                                    MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                                }
                            }
                        }
                        else if ((e.ColumnIndex == 3 || e.ColumnIndex == 4) && Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != TxtPartyCode.Text) //&& GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                        {
                            DataTable dts = new DataTable();
                            dts = BL.SelectPurDetailsImport(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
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
                                }
                                else
                                {

                                    dt = BL.SelectPurDetailsImport("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, "", "", GrdAccount.CurrentRow.Cells[1].Value.ToString(), "");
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
                            else
                            {
                                if (Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value) != "" && (Convert.ToDouble(GrdAccount.CurrentRow.Cells[3].Value) >= 0 || (Convert.ToDouble(GrdAccount.CurrentRow.Cells[4].Value) > 0)))
                                {
                                    String dtbillref = SW.SWGet_NameTwo("billreference", "tbl_account", "AccCode", Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);

                                    if (dtbillref == "YES")
                                    {
                                        if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";
                                        if (e.ColumnIndex == 4)
                                        {
                                            Flag_D_C_BR = 1;
                                        }
                                        else
                                        {
                                            Flag_D_C_BR = 0;
                                        }
                                        GrpBills.Visible = true;
                                        GrpBills.BringToFront();
                                        GrdSupplierPayment.Focus();
                                        int intBillCount = 0;
                                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                                        {
                                            txtAmount = GrdAccount.CurrentRow.Cells[3].Value.ToString();
                                        }
                                        else
                                        {
                                            txtAmount = GrdAccount.CurrentRow.Cells[4].Value.ToString();
                                        }

                                        SohwLedgerValue(GrdAccount.CurrentRow.Cells[1].Value.ToString());
                                        GrdSupplierPayment.Focus();

                                        if (DtDataBills.Rows.Count > 0)
                                        {
                                            GrdSupplierPayment.Rows.Clear();

                                            if (DtDataBills.Rows.Count > 0)
                                            {
                                                for (int i = 0; i < DtDataBills.Rows.Count; i++)
                                                {
                                                    if ((DtDataBills.Rows[i]["VoucherNo"].ToString() == TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim()) & (DtDataBills.Rows[i]["AccCode"].ToString() == GrdAccount.CurrentRow.Cells[1].Value.ToString()))// & (DtDataBills.Rows[i]["RowNo"].ToString() == GrdAccount.CurrentRow.Index.ToString()))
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
                                                    dt = BL.SelectPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim(), "PendingBills", MdlAuto.StrAccYear, GrdAccount.CurrentRow.Cells[1].Value.ToString(), TxtVoucherDate.Text, DtDataBills);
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
                                                            BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdAccount.CurrentRow.Cells[1].Value.ToString(), "", "");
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
                                            dt = BL.SelectBankPayments(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "Bills", MdlAuto.StrAccYear, TxtVoucherDate.Text, "", GrdAccount.CurrentRow.Cells[1].Value.ToString(), "", "");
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
                                                    BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdAccount.CurrentRow.Cells[1].Value.ToString(), "", "");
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
                        }
                    }
                    int count = 0;
                    count = GrdAccount.Rows.Count;
                    CurrentRow = GrdAccount.CurrentRow.Index;

                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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
                        else if (GrdSupplierPayment.Rows[i].Cells[9].Value.ToString() == "Credit" && GrdSupplierPayment.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                        {
                            NewReffCrTotal = NewReffCrTotal + (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[4].Value));
                        }
                    }
                }

                TxtTotCredit.Text = Math.Round((CrTotal + NewReffCrTotal), 2).ToString();
                TxtDebit.Text = Math.Round((dblTotal + NewReffTotal), 2).ToString();
                TxtDiffCrDr.Text = Math.Round((Convert.ToDouble(TxtDebit.Text) - Convert.ToDouble(TxtTotCredit.Text)), 2).ToString();
                TxtDifference.Text = Math.Round((Convert.ToDouble(txtLedgerValue.Text) - Convert.ToDouble(TxtDiffCrDr.Text)), 2).ToString();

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
                TxtDebit.Text = Math.Round((dblTotal + NewReffTotal), 2).ToString();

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
                        GrdAccount.CurrentRow.Cells[4].Value = txtTotalSerValue.Text;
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

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdAccount.CurrentCell.ColumnIndex == 1)
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                FrmV.Show(this);
            }
            else
            {
                // e.SuppressKeyPress = false;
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbGRN.Text != "")
                {
                    //if (CmbPartyType.Text == "Supplier")
                    //{
                    Callsearch("SuppPo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                    //}
                    //else
                    //{
                    //    Callsearch("SubConPo");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImport");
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

        private void TxtPartyCode_Enter(object sender, EventArgs e)
        {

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                        FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    if (CmbPartyType.Text == "SubContractor")
                        //    {
                        //        Callsearch("SubConPo");
                        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                    e.Handled = true;
                    //}
                    //else
                    //{
                    //    Callsearch("SubConPo");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImport");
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

        private void TxtPartyCode_Leave(object sender, EventArgs e)
        {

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
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurBillImportHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
                        if (Temp != "")
                        {
                            MessageBox.Show("Bill No Already Exits", CompanyName);
                            TxtBillNo.Clear();
                        }
                    }
                }
                else
                {
                    String BillNo = SW.SWGet_Name("BillNo", "Tbl_PurBillImportHd", "VoucherNo", txtCodeGen.Text + TxtVoucherNo.Text);
                    if (TxtBillNo.Text != "" && TxtPartyCode.Text != "" && BillNo != TxtBillNo.Text)
                    {
                        String Temp = "";
                        Temp = SW.SWGetTblFld("VoucherNo", "Tbl_PurBillImportHd", "PartyCode", TxtPartyCode.Text, "BillNo", TxtBillNo.Text, "", "");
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

        public void FillTracking(string voucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
            //FrmImportPurchaseBill_Activated("", e);
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            string Vouch = voucherNo;

            //string[] Vouchno;
            //Vouchno = Vouch.Split("/".ToCharArray());
            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_PurBillImportHd", "VoucherNo", Vouch);
            TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            //TxtAccountYear.Text = Vouchno[1];
            TxtVoucherDate.Text = Convert.ToDateTime(SW.SWGet_Name("VoucherDate", "Tbl_PurBillImportHd", "VoucherNo", Vouch)).ToString("dd/MM/yyyy");
            DisplayHeaderTable("SelectHd", voucherNo);
            DisplayGRNDetails("SelectGRN", voucherNo);
            DisplayAccountDetails("SelectAccount", voucherNo);
            DisplayItemDetails("SelectBill", voucherNo);
            DisplayHeaderTable("SelectHd", voucherNo);
            DisplayCostCentre(voucherNo, "SelectCostCentre");
            DisplayBillDetails(voucherNo);
            AccountTotalCal();
            //DisplayPendingBills();
            TbCtrlPurchaseBill.SelectedTab = Add;
            SW.SWFormButtonStatus(this, "Update");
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

        private void CmbPurBillType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurBillType.Text == "Purchase")
                {
                    FlagG = "PVI";
                    //lblCurrency.Visible = true;
                    //txtCurrencyValue.Visible = true;
                }
                else if (CmbPurBillType.Text == "Asset")
                {
                    FlagG = "AVI";
                    //lblCurrency.Visible = false;
                    //txtCurrencyValue.Visible = false;
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    LblCostHelp.Visible = false;
                    CodeGen();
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {

                lblqty.Visible = true;
                txtTotalQty.Visible = true;

                if (CmbGRN.SelectedIndex < 0)
                {
                    MessageBox.Show("select GRN Type");
                }
                else
                {
                    if (txtCurrencyValue.Text != "")
                    {
                        dt = BL.SelectPurDetailsImport("", "BtnProcess", "", "", "", "", "", "", "", "");
                        for (int i = 0; i < GrdGRN.Rows.Count - 1; i++)
                        {
                            if (Convert.ToInt16(GrdGRN.Rows[i].Cells[0].Value) == 1)
                            {
                                DataTable dtp = new DataTable();
                                dtp = BL.PurchBillInsImport(TxtVoucherNo.Text + "/" + TxtAccountYear.Text, Convert.ToString(GrdGRN.Rows[i].Cells[1].Value), Convert.ToString(GrdGRN.Rows[i].Cells[6].Value),
                                Convert.ToString(GrdGRN.Rows[i].Cells[10].Value), Convert.ToInt16(i + 1));
                            }
                        }
                        DataTable dtcal = new DataTable();
                        dtcal = BL.SelectMatCalcImport();
                        if (dtcal.Rows.Count > 0)
                        {
                            GrdBill.Rows.Clear();
                            double dblTotalAmt = 0;
                            int intLabour = 0;
                            for (int i = 0; i < dtcal.Rows.Count; i++)
                            {
                                GrdBill.Rows.Add();
                                intLabour = 0;
                                double dd = 0.0000;
                                double AccRate = 0.0000;
                                dd=(Convert.ToDouble(dtcal.Rows[i]["Rate"].ToString()) * Convert.ToDouble(txtCurrencyValue.Text));
                              
                                // AccRate = (Convert.ToDouble(dtcal.Rows[i]["Rate"].ToString()) * Convert.ToDouble(txtCurrencyValue.Text)) +  ( dd * 0.01 ) ;

                                AccRate = (Convert.ToDouble(dtcal.Rows[i]["Rate"].ToString()) * Convert.ToDouble(txtCurrencyValue.Text));
                                
                                GrdBill.Rows[i].Cells[0].Value = dtcal.Rows[i]["ItemCode"].ToString();
                                GrdBill.Rows[i].Cells[1].Value = dtcal.Rows[i]["ItemName"].ToString();
                                GrdBill.Rows[i].Cells[2].Value = dtcal.Rows[i]["Qty"].ToString();
                                GrdBill.Rows[i].Cells[3].Value = dd.ToString();
                                    //dtcal.Rows[i]["Rate"].ToString();
                                GrdBill.Rows[i].Cells[3].ReadOnly = false;
                                GrdBill.Rows[i].Cells[4].Value = "0.00";

                                if (string.IsNullOrEmpty(txtTotalMaterCostOtherCharges.Text))
                                {
                                    txtTotalMaterCostOtherCharges.Text = "0";
                                }



                                GrdBill.Rows[i].Cells[5].Value = Convert.ToDouble(Convert.ToDouble(dtcal.Rows[i]["Qty"].ToString()) * Convert.ToDouble(dd.ToString())); 

                                GrdBill.Rows[i].Cells[8].Value =  dd.ToString();
                                GrdBill.Rows[i].Cells[10].Value = dd.ToString();


                                GrdBill.Rows[i].Cells[8].Value = AccRate.ToString();
                                GrdBill.Rows[i].Cells[10].Value = AccRate.ToString();

                                dblTotalAmt = dblTotalAmt + Convert.ToDouble(dtcal.Rows[i]["Qty"].ToString()) * Convert.ToDouble(dd.ToString());
                                GrdBill.Rows[i].Cells[8].ReadOnly = false;

                                if (CmbPurBillType.Text == "Import")
                                {
                                    DataTable DtRate = new DataTable();
                                    DtRate = BL.SelectPurDetailsImport(TxtPartyCode.Text, "INRRate", "", "", "", dtcal.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                                    if (DtRate.Rows.Count > 0)
                                    {
                                        GrdBill.Rows[i].Cells[12].Value = DtRate.Rows[0]["INRRate"].ToString();
                                    }
                                }
                                GrdBill.Rows[i].Cells[27].Value="0.00";
                                GrdBill.Rows[i].Cells[28].Value = "0.00";

                            }
                           
                            
                            
                            ////if (intLabour == 0)
                            ////{
                            ////    string strMainCode = "";
                            ////    string strSubCode = "";
                            ////    strMainCode = SW.SWGet_Name("MainGroup", "ViwAccountItemDetails", "ItemCode", dtcal.Rows[0]["ItemCode"].ToString());
                            ////    strSubCode = SW.SWGet_Name("SubGroup", "ViwAccountItemDetails", "ItemCode", dtcal.Rows[0]["ItemCode"].ToString());
                            ////    string strAccCode = "";
                            ////    string strAccName = "";
                            ////    if (strMainCode == "FG")
                            ////    {
                            ////        strAccCode = SW.SWGet_NameFour("AccCode", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE - IMPORT","Accyear",MdlAuto.StrAccYear);
                            ////        strAccName = SW.SWGet_NameFour("AccName", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE - IMPORT", "Accyear", MdlAuto.StrAccYear);
                            ////    }
                            ////    else
                            ////    {
                            ////        strAccCode = SW.SWGet_NameThree("AccCode", "tbl_account", "MainGroupCode", strMainCode, "Acchead", "PURCHASE - IMPORT","Accyear",MdlAuto.StrAccYear);
                            ////        strAccName = SW.SWGet_NameThree("AccName", "tbl_account", "MainGroupCode", strMainCode, "Acchead", "PURCHASE - IMPORT", "Accyear", MdlAuto.StrAccYear);
                            ////    }
                            ////    GrdAccount.Rows.Clear();

                            ////    if (strAccCode != "")
                            ////    {
                            ////        GrdAccount.Rows.Add();
                            ////        GrdAccount.Rows[0].Cells[0].Value = "BY";
                            ////        GrdAccount.Rows[0].Cells[1].Value = strAccCode;
                            ////        GrdAccount.Rows[0].Cells[2].Value = strAccName;
                            ////        GrdAccount.Rows[0].Cells[3].Value = dblTotalAmt;
                            ////        GrdAccount.Rows[0].Cells[4].Value = "0.00";
                            ////    }
                            ////    else
                            ////    {
                            ////        GrdAccount.Rows.Add();
                            ////        GrdAccount.Rows[0].Cells[0].Value = "BY";
                            ////        GrdAccount.Rows[0].Cells[1].Value = "A01056"; //  strAccCode;
                            ////        GrdAccount.Rows[0].Cells[2].Value = "PURCHASE - IMPORT"; // strAccName;
                            ////        GrdAccount.Rows[0].Cells[3].Value = dblTotalAmt;
                            ////        GrdAccount.Rows[0].Cells[4].Value = "0.00";
                            ////    }
                            ////}
                            ////else
                            ////{
                            ////    GrdAccount.Rows.Clear();
                            ////    GrdAccount.Rows.Add();
                            ////    GrdAccount.Rows[0].Cells[0].Value = "BY";
                            ////    GrdAccount.Rows[0].Cells[1].Value = "A00654";
                            ////    GrdAccount.Rows[0].Cells[2].Value = "LABOUR CHARGES";
                            ////    GrdAccount.Rows[0].Cells[3].Value = dblTotalAmt;
                            ////    GrdAccount.Rows[0].Cells[4].Value = "0.00";
                            ////}




                        }
                        MessageBox.Show("Process Completed", SW.strCompanyName);
                        lblqty.Visible = true;
                        txtTotalQty.Visible = true;
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
                        {
                            GridCalculate();
                            SubTotal();
                        }
                        GrdBill.Focus();
                        TblCtrlPB.SelectedTab = Material;
                    }
                    else
                    {
                        MessageBox.Show("Enter curreny value", SW.strCompanyName);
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

        private void GrdGRN_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                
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

        private void GrdGRN_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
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

        private void TxtVoucherDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtVoucherDate.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        CodeGennew();
                        ////string strmaxdate = "";
                        ////if (TxtVoucherDate.Text != "")
                        ////{
                        ////    strmaxdate = SW.SWGetMaxDate("Tbl_PurBillImportHd", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text);
                        ////    if (strmaxdate != "")
                        ////    {
                        ////        if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                        ////        {
                        ////            TxtVoucherDate.Text = "";
                        ////            MessageBox.Show("Invalid Date");
                        ////        }
                        ////    }
                        ////}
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

        private void DTP1_Leave(object sender, EventArgs e)
        {
            try
            {
                //string strmaxdate = "";
                ////if (TxtVoucherDate.Text != "")
                //{
                //    strmaxdate = SW.SWGetMaxDate("Tbl_PurBillImportHd", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "LocationCode", TxtLocationCode.Text);
                //    if (strmaxdate != "")
                //    {
                //        if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                //        {
                //            TxtVoucherDate.Text = "";
                //            MessageBox.Show("Invalid Date");
                //        }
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

        private void TxtBillNo_Validated(object sender, EventArgs e)
        {
            ValidateDate();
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
                        if (GrdCostCenter.Rows[i].Cells[0].Value.ToString() != "")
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
                            GrdGRN.Tag = "OSOOOOSSNOOOOO";
                        }
                        else if (CmbGRN.Text == "Without GRN")
                        {
                            GrdGRN.Tag = "OOOOOOOOOOOOOO";
                        }

                        for (int i = 0; i < GrdGRN.RowCount - 1; i++)
                        {
                            if (Convert.ToString(GrdGRN.Rows[i].Cells[0].Value) == "True")
                            {
                                if (GrdGRN.Rows[i].Cells[2].Value.ToString() == "" || GrdGRN.Rows[i].Cells[2].Value.ToString() == "null")
                                {
                                    MessageBox.Show("DCNo should not be empty in Row No:" + (i + 1), SW.strCompanyName);
                                    return;
                                }
                            }
                        }
                        if (TxtVoucherDate.Text == "")
                        {
                            MessageBox.Show("Voucher Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                                        if (SW.ChkRepeatData("Tbl_PurBillImportHd", "VoucherNo", TxtVoucherNo.Text + "/" + TxtAccountYear.Text))
                                        {
                                            if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                            if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                            if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                            {
                                                MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                                return;
                                            }
                                            if (ChkInnerQtyNew() == false)
                                            {
                                                return;
                                            }
                                            if (InnerGridChk() == false)
                                            {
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
                else
                {
                    StrAction = "Update";
                    if (CmbGRN.Text == "With GRN")
                    {
                        GrdGRN.Tag = "OSOOOOSSNOOOOO";
                    }
                    else if (CmbGRN.Text == "Without GRN")
                    {
                        GrdGRN.Tag = "OOOOOOOOOOOOOO";
                    }
                    if (TxtVoucherNo.Text != "")
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdGRN))
                            {
                                if (SW.SWGridValidate(GrdBill))
                                {
                                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();

                                    

                                    if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                    if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                                    if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                                    {
                                        MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                                        return;
                                    }
                                    if (TxtVoucherDate.Text == "")
                                    {
                                        MessageBox.Show("Voucher Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                                        return;
                                    }
                                    if (ChkInnerQtyNew() == false)
                                    {
                                        return;
                                    }
                                    if (InnerGridChk() == false)
                                    {
                                        return;
                                    }
                                   
                                    String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                                    if (MdlAuto.AccountEditable == 0)
                                    {
                                        if (ChkMovedBills(com, "PVI") == false)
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
                                        if (ChkMovedBills(com, "PVI") == false)
                                        {
                                            if (PTotalAmount != Convert.ToDouble(TxtNetTot.Text))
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
                                    else
                                    {
                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            ChangeRecord(StrAction);
                                        }
                                    }
                                    
                                    /*if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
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

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "IPB";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVoucherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    GrdBillDetails.Rows.Clear();
                    grdAttachement.Rows.Clear();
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



        public void DisplayAccountDetails(String Type4, String VoucheNo)
        {
            DataTable DtAcc = new DataTable();
            DtAcc = BL.SelectPurDetailsImport(VoucheNo, "SelectAccount", "", "", "", "","","","","");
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
        public void DisplayAttact(String Type5, String VoucherNo)
        {
            DataTable DtAcc = new DataTable();
            DtAcc = BL.SelectPurDetailsImport(VoucherNo, "SelectAttachet", "", "", "", "", "", "", "", "");
            if (DtAcc.Rows.Count > 0)
            {
                grdAttachement.Rows.Clear();
                for (int i = 0; i < DtAcc.Rows.Count; i++)
                {
                    grdAttachement.Rows.Add();
                    grdAttachement.Rows[i].Cells[0].Value = DtAcc.Rows[i]["VoucherNo"].ToString();
                    grdAttachement.Rows[i].Cells[1].Value = DtAcc.Rows[i]["VoucherDate"].ToString();
                    grdAttachement.Rows[i].Cells[2].Value = DtAcc.Rows[i]["PartyCode"].ToString();
                    grdAttachement.Rows[i].Cells[3].Value = DtAcc.Rows[i]["PartyName"].ToString();
                    grdAttachement.Rows[i].Cells[4].Value = DtAcc.Rows[i]["VoucherAmount"].ToString();
                    grdAttachement.Rows[i].Cells[5].Value = DtAcc.Rows[i]["MaterialCost"].ToString();
                }
            }
        }

        public void DisplayItemDetails(String Type3, String VoucheNo)
        {
            DtItems = BL.SelectPurDetailsImport(VoucheNo, "SelectBill", "", "", "", "","","","","");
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
                    GrdBill.Rows[i].Cells[4].Value = DtItems.Rows[i]["RateDiff"].ToString();
                    GrdBill.Rows[i].Cells[5].Value = DtItems.Rows[i]["Amount"].ToString();
                    GrdBill.Rows[i].Cells[6].Value = DtItems.Rows[i]["Freight"].ToString();
                    GrdBill.Rows[i].Cells[7].Value = DtItems.Rows[i]["Insurance"].ToString();
                    GrdBill.Rows[i].Cells[8].Value = DtItems.Rows[i]["AccRate"].ToString();
                    GrdBill.Rows[i].Cells[9].Value = DtItems.Rows[i]["AccAmount"].ToString();
                    GrdBill.Rows[i].Cells[10].Value = DtItems.Rows[i]["ServiceRate"].ToString();
                    GrdBill.Rows[i].Cells[11].Value = DtItems.Rows[i]["ServiceAmount"].ToString();
                    GrdBill.Rows[i].Cells[12].Value = DtItems.Rows[i]["INRRate"].ToString();
                    GrdBill.Rows[i].Cells[13].Value = DtItems.Rows[i]["AccountLedger"].ToString();
                    GrdBill.Rows[i].Cells[14].Value = DtItems.Rows[i]["GSTPercentage"].ToString();
                    GrdBill.Rows[i].Cells[15].Value = DtItems.Rows[i]["CustomDutyPer"].ToString();
                    GrdBill.Rows[i].Cells[16].Value = DtItems.Rows[i]["CustomDutyAmount"].ToString();
                    GrdBill.Rows[i].Cells[17].Value = DtItems.Rows[i]["EduCessAmount"].ToString();
                    GrdBill.Rows[i].Cells[18].Value = DtItems.Rows[i]["HEduCessAmount"].ToString();
                    GrdBill.Rows[i].Cells[19].Value = DtItems.Rows[i]["IGSTPercentage"].ToString();
                    GrdBill.Rows[i].Cells[20].Value = DtItems.Rows[i]["IGSTAmount"].ToString();
                    GrdBill.Rows[i].Cells[21].Value = DtItems.Rows[i]["CessPercentage"].ToString();
                    GrdBill.Rows[i].Cells[22].Value = DtItems.Rows[i]["CessAmount"].ToString();
                    GrdBill.Rows[i].Cells[23].Value = DtItems.Rows[i]["NetAmount"].ToString();
                    GrdBill.Rows[i].Cells[24].Value = DtItems.Rows[i]["CustomDutyLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells[25].Value = DtItems.Rows[i]["IGSTLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells[26].Value = DtItems.Rows[i]["CessLedgerCode"].ToString();
                    GrdBill.Rows[i].Cells[27].Value = DtItems.Rows[i]["LandingCost"].ToString();
                    GrdBill.Rows[i].Cells[28].Value = DtItems.Rows[i]["LandingAmount"].ToString();


                }
                SW.SWRowHeaderNo(GrdBill);
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
                {
                    GridCalculate();
                }
            }
        }



        public void DisplayGRNDetails(String Type2, String VoucheNo)
        {
            DataTable DtGrn = new DataTable();
            DtGrn = BL.SelectPurDetailsImport(VoucheNo, "SelectGRN", "", "", "", "","","","","");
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



        public void DisplayHeaderTable(String Type, String VoucheNo)
        {
            //String LocationCode = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[5].Value);
            DtBill = BL.SelectPurDetailsImport(VoucheNo, "SelectHd", "", "", "", "","","","","");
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
               
                TxtSubTotal.Text = DtBill.Rows[0]["SubTotal"].ToString();
                TxtBillAmt.Text = DtBill.Rows[0]["BillAmount"].ToString();
                txtBillDiffAmt.Text = DtBill.Rows[0]["BillDifferentAmount"].ToString();


                txtCustdutyper.Text = DtBill.Rows[0]["CusDutyPer"].ToString();
                txtCusDutyAmt.Text = DtBill.Rows[0]["CusDutyAmount"].ToString();

                txtCVDPer.Text = DtBill.Rows[0]["CVDPer"].ToString();
                txtCVDAmount.Text = DtBill.Rows[0]["CVDAmount"].ToString();

                txtCusCessPer.Text = DtBill.Rows[0]["CusCessPer"].ToString();
                txtCusCessAmt.Text = DtBill.Rows[0]["CusCessAmount"].ToString();

                txtCusShPer.Text = DtBill.Rows[0]["CusShCessPer"].ToString();
                txtCusShAmt.Text = DtBill.Rows[0]["CusShCessAmount"].ToString();

                txtCessPer.Text = DtBill.Rows[0]["CessPerchentage"].ToString();
                txtCessAmt.Text = DtBill.Rows[0]["CessAmount"].ToString();

                txtShPer.Text = DtBill.Rows[0]["ShCessPerchentage"].ToString();
                txtShAmt.Text = DtBill.Rows[0]["ShCessAmount"].ToString();


                txtAdddutyper.Text = DtBill.Rows[0]["AddDutyPer"].ToString();
                txtAdddutyAmt.Text = DtBill.Rows[0]["AdddutyAmount"].ToString();

                txtEDDesCode.Text = DtBill.Rows[0]["TaxAccountCode"].ToString();
                txtEdDesName.Text = DtBill.Rows[0]["TaxAccountName"].ToString();


                if (DtBill.Rows[0]["InputEligible"].ToString() == "1")
                {
                    chkEdEligible.Checked = true;
                }
                else
                {
                    chkEdEligible.Checked = false;
                }


                TxtGrandTot.Text = DtBill.Rows[0]["GrandTotal"].ToString();
                //TxtSubTotal.Text = DtBill.Rows[0]["GrandTotal"].ToString();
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


                txtCusDutyLedgerCode.Text = DtBill.Rows[0]["CusDutyAccCode"].ToString();
                txtCustDutyLedgerName.Text = DtBill.Rows[0]["CusDutyAccName"].ToString();

                txtCVDLedCode.Text = DtBill.Rows[0]["CVDPerAccCode"].ToString();
                txtCVDLedgerName.Text = DtBill.Rows[0]["CVDAccName"].ToString();
                
                txtCusCessLedgerCode.Text = DtBill.Rows[0]["CessPerAccCode"].ToString();
                txtCusCessLedgerName.Text = DtBill.Rows[0]["CessAccName"].ToString();

                txtCusShCessLedCode.Text = DtBill.Rows[0]["CusShCessPerAccCode"].ToString();
                txtCusShCessLedName.Text = DtBill.Rows[0]["CusShCessAccName"].ToString();

                txtCessLedCode.Text = DtBill.Rows[0]["CessPerAccCode"].ToString();
                txtCessLedName.Text = DtBill.Rows[0]["CessAccName"].ToString();

                txtSHCessLedCode.Text = DtBill.Rows[0]["ShCessPErAccCode"].ToString();
                txtSHCessLedName.Text = DtBill.Rows[0]["ShCessAccName"].ToString();

                txtAddDutyLedCode.Text = DtBill.Rows[0]["AddDutyPerAccCode"].ToString();
                txtAddDutyLedName.Text = DtBill.Rows[0]["AddDutyAccName"].ToString();

                txtCurrencyValue.Text =DtBill.Rows[0]["CurrencyValue"].ToString();
                TxtShipmentNo.Text = DtBill.Rows[0]["ShipmentNo"].ToString();
                if (Convert.ToString(DtBill.Rows[0]["ShipmentDate"]) == "")
                {
                    TxtShipDate.Text = "";
                }
                else
                {
                    TxtShipDate.Text = Convert.ToDateTime(DtBill.Rows[0]["ShipmentDate"]).ToString("dd/MM/yyyy");
                }
                cboRoundOff.Text = DtBill.Rows[0]["RoundOffType"].ToString();
                txtRoundOff.Text = DtBill.Rows[0]["RoundOffValue"].ToString();
            }
        }

        private void FrmImportPurchaseBill_Load(object sender, EventArgs e)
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
                SW.SWGridColor(GrdBillDetails);
                SW.SWRowHeaderNo(GrdBillDetails);
                SW.SWGridColor(grdAttachement);
                SW.SWRowHeaderNo(grdAttachement);
                SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Load");
                TxtPartyName.Focus();
                DTP1.Enabled = true;
                PnlCostCenter.Visible = false;
                panelAttach.Visible = false;
                TxtLocationCode.Focus();
                //CmbAttachement.Text = "Attachement";
                chkEdEligible.Checked = true;

                Digit();


                GrdAccount.Rows[0].Cells[0].Value = "BY";
                DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCentreCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCentreName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtData5.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PaymentNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PaymentDate", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReffNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReffDate", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SlNo", typeof(int)));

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


                DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));

                DtAccountDetGST.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtAccountDetGST.Columns.Add(new DataColumn("AccountNAme", typeof(string)));
                DtAccountDetGST.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtAccountDetGST.Columns.Add(new DataColumn("Debit", typeof(double)));
                //  GrdAccount.Rows[0].Cells[0].Value = "BY";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);

                if (CmbPurBillType.Text == "")
                {
                    CmbPurBillType.Text="Purchase";
                }
                EnterLeave();
                CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                if (CurrencyValue == "Yes")
                {
                    txtCurrencyValue.ReadOnly = true;
                }
             
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmImportPurchaseBill_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmImportPurchaseBill_FormClosing(object sender, FormClosingEventArgs e)
        {

            try
            {
                SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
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

        private void FrmImportPurchaseBill_Activated(object sender, EventArgs e)
        {
            try
                {
                //    String Temp = "";
                //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Purchase Bill Entry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //    if (Temp == "")
                //    {
                //        MdlAuto.StrUpate = "0";
                //    }
                //    else
                //    {
                //        MdlAuto.StrUpate = "1";
                //    }
                //    String Temp1 = "";
                //    Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Purchase Bill Entry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //    if (Temp1 == "")
                //    {
                //        MdlAuto.StrDelete = "0";
                //    }
                //    else
                //    {
                //        MdlAuto.StrDelete = "1";
                //    }

                    MdlAuto.StrUpate = "1";
                    MdlAuto.StrDelete = "1";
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

                    if (Load == "Load")
                    {
                        dt = BL.SelectPurDetailsImport("", "FillGrid", MdlAuto.StrAccYear, "", "", "","","","","");
                    }
                    else if (Load == "Process")
                    {
                        dt = BL.SelectPurDetailsImport(TxtSVocherNo.Text, "Filter", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtLocationCode.Text,TxtSBillNo.Text,TxtSRefNo.Text,TxtsAcccode.Text,TxtSPartyCode.Text);
                    }
                    else
                    {
                        dt = BL.SelectPurDetailsImport("", "FillGrid1", MdlAuto.StrAccYear, "", "", "","","","","");
                    }
                    if (dt.Rows.Count > 0)
                    {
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

        private void TxtSVocherNo_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtSPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                txtSLocationName.Clear();
                txtSLocationCode.Clear();
                TxtSPartyCode.Clear();
                TxtSPartyName.Clear();
                TxtsAcccode.Clear();
                TxtSVocherNo.Clear();
                TxtSBillNo.Clear();
                TxtSRefNo.Clear();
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

        private void GrdPurchaseBill_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPurchaseBill.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
                       //FrmImportPurchaseBill_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = false;
                        string Vouch = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
                        //string Vouch1 = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value);
                        //string[] Vouchno;
                        //Vouchno = Vouch.Split("/".ToCharArray());
                        TxtLocationCode.Text = Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[7].Value);
                        TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        //TxtVoucherNo.Text = Vouch1.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        //TxtAccountYear.Text = Vouchno[1];
                        TxtVoucherDate.Text = Convert.ToDateTime(GrdPurchaseBill.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayGRNDetails("SelectGRN", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayAccountDetails("SelectAccount", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayAttact("SelectAttachet", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayItemDetails("SelectBill", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));
                        DisplayCostCentre(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "SelectCostCentre");
                        DisplayBillDetails(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value));

                        DtDataBills = new DataTable();
                        DtDataBills = BL.SelectPurDetailsImport(Vouch, "SelectBillDetails", "", "", "", "", "", "", "", "");
                        AccountTotalCal();
                        SubTotal1();
                        SubTotal2();
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "IMPORT BILL");
                        if (DTValue.Rows.Count > 0)
                        {
                            PTotalAmount = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PTotalAmount = 0;
                        }
                        //PTotalAmount = Convert.ToDouble(TxtTotalDebit.Text);
                        //DisplayPendingBills();
                        TbCtrlPurchaseBill.SelectedTab = Add;
                        Btn1.Visible = true;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPurchaseBill.CurrentCell.ColumnIndex == 9)
                    {
                        SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
                        //FrmImportPurchaseBill_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Voucher No", "Tbl_SupplierPaymentDt", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "Supplier Payment") == false)
                        {
                            return;
                        }
                        // if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                                            {
                                               // if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                                                {
                                                //    if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                                                {
                                                  //  if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                                    {
                                                    //    if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                                        {
                                                      //      if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                                            {
                                                                if (ChkMovedBills(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "PVI") == false)
                                                                {
                                                                    return;
                                                                }
                                                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                                                {
                                                                    String StrDeleteErrorResult;
                                                                    DataTable DeleteDtData = new DataTable();
                                                                    DeleteDtData = BL.SelectPurDetailsImport(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", "", "", "", "");
                                                                    DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdPurchaseBill.CurrentRow.Cells[0].Value), "IPB", "Delete");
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

        private void textBox5_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdCostCenter_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdGRN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdBill_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void TxtBillNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtBillDate_Validated(object sender, EventArgs e)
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {
                TxtBillDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void txtCodeGen_Validating(object sender, CancelEventArgs e)
        {

        }

        private void txtEDDesCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtEdDesName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TbCtrlPurchaseBill_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlPurchaseBill.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Accounts", "Import Purchase Bill GST");
                    FillGrid("Load");
                    StrAction = "Cancel";
                    SW.SWCntrlsClear(this);
                    GrdGRN.Rows.Clear();
                    GrdBill.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    GrdBillDetails.Rows.Clear();
                    grdAttachement.Rows.Clear();
                    SW.SWFormButtonStatus(this, "Cancel");
                    //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    EnterLeave();
 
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



        public void DisplayPendingBills()
        {
            DataTable Dt2 = new DataTable();
            Dt2 = BL.SelectPurDetailsImport("","PendingBills","", "","","","","","","");
            if (Dt2.Rows.Count > 0)
            {
                GrdBillDetails.Rows.Clear();
                for (int i = 0; i < Dt2.Rows.Count; i++)
                {
                    GrdBillDetails.Rows.Add();
                    GrdBillDetails.Rows[i].Cells[0].Value = Dt2.Rows[i]["VoucherNo"].ToString();
                    GrdBillDetails.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt2.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                    GrdBillDetails.Rows[i].Cells[2].Value = Dt2.Rows[i]["ReffNo"].ToString();
                    GrdBillDetails.Rows[i].Cells[3].Value = Convert.ToDateTime(Dt2.Rows[i]["ReffDate"]).ToString("dd/MM/yyyy");
                    GrdBillDetails.Rows[i].Cells[4].Value = Dt2.Rows[i]["Amount"].ToString();
                }

                 
            }
        }


        public void DisplayBillDetails(string VoucherNo)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectPurDetailsImport(VoucherNo, "PurBillReff", "", "", "", "","","","","");
            if (Dt.Rows.Count > 0)
            {
                GrdBillDetails.Rows.Clear();
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GrdBillDetails.Rows.Add();
                    GrdBillDetails.Rows[i].Cells[0].Value = Dt.Rows[i]["PaymentNo"].ToString();
                    GrdBillDetails.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["PaymentDate"]).ToString("dd/MM/yyyy");
                    GrdBillDetails.Rows[i].Cells[2].Value = Dt.Rows[i]["ReffNo"].ToString();
                    GrdBillDetails.Rows[i].Cells[3].Value = Convert.ToDateTime(Dt.Rows[i]["ReffDate"]).ToString("dd/MM/yyyy");
                    GrdBillDetails.Rows[i].Cells[4].Value = Dt.Rows[i]["Amount"].ToString();
                    if (Dt.Rows[i]["Flag"].ToString() == "1")
                    {
                        GrdBillDetails.Rows[i].Cells[5].Value = true;
                    }
                    else
                    {
                        GrdBillDetails.Rows[i].Cells[5].Value = false;
                    }
                    
                }


            }
        }

        private void GrdBillDetails_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBillDetails);
        }

        private void txtCurrencyValue_TextChanged(object sender, EventArgs e)
        {
           
        }

      

        private void txtCurrencyValue_Leave(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
            {
                GridCalculate();
                SubTotal();
            }
        }

        private void txtCurrencyValue_Validated(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[0].Cells[0].Value)))
            {
                GridCalculate();
                SubTotal();
            }
        }

        private void txtCurrencyValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                 
                SW.SWNumeric(txtCurrencyValue.Text, e);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPurBillType_Validated(object sender, EventArgs e)
        {
            if (CmbPurBillType.Text == "Purchase")
            {
                FlagG = "PVI";
                //lblCurrency.Visible = true;
                //txtCurrencyValue.Visible = true;
            }
            else if (CmbPurBillType.Text == "Asset")
            {
                FlagG = "AVI";
                //lblCurrency.Visible = false;
                //txtCurrencyValue.Visible = false;
            }
        }

        private void ChkRndAmt_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void TxtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SBillNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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

        private void Add_Click(object sender, EventArgs e)
        {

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

            TxtSRefNo.ForeColor = Color.Gray;
            TxtSRefNo.Text = "Press F1 For Help";
            this.TxtSRefNo.Leave += new System.EventHandler(this.TxtSRefNo_Leave);
            this.TxtSRefNo.Enter += new System.EventHandler(this.TxtSRefNo_Enter);

            TxtSBillNo.ForeColor = Color.Gray;
            TxtSBillNo.Text = "Press F1 For Help";
            this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
            this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);

            txtsAccname.ForeColor = Color.Gray;
            txtsAccname.Text = "Press F1 For Help";
            this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
            this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);
        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVocherNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SVoucherNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
            if (TxtSVocherNo.Text == "Press F1 For Help")
            {
                TxtSVocherNo.Text = "";
                TxtSVocherNo.ForeColor = Color.Black;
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

        private void TxtSVocherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SVoucherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtSVocherNo.Clear();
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

        private void TxtSVocherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SVoucherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void TxtSRefNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SRefNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void TxtSRefNo_Enter(object sender, EventArgs e)
        {
            if (TxtSRefNo.Text == "Press F1 For Help")
            {
                TxtSRefNo.Text = "";
                TxtSRefNo.ForeColor = Color.Black;
            }
        }

        private void TxtSRefNo_Leave(object sender, EventArgs e)
        {
            if (TxtSRefNo.Text.Length == 0)
            {
                TxtSRefNo.Text = "Press F1 For Help";
                TxtSRefNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSRefNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SRefNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtSRefNo.Clear();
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

        private void TxtSRefNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SRefNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSRefNo.Clear();
                }
              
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
                Callsearch("SAccountCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void txtsAccname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SAccountCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtsAcccode.Clear();
                        txtsAccname.Clear();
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

        private void txtsAccname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SAccountCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtsAcccode.Clear();
                    txtsAccname.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SPartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void TxtSPartyName_Enter(object sender, EventArgs e)
        {
            if (TxtSPartyName.Text == "Press F1 For Help")
            {
                TxtSPartyName.Text = "";
                TxtSPartyName.ForeColor = Color.Black;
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

        private void TxtSPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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
                txtSLocationName.Clear();
                txtSLocationCode.Clear();
                TxtSPartyCode.Clear();
                TxtSPartyName.Clear();
                TxtsAcccode.Clear();
                TxtSVocherNo.Clear();
                TxtSBillNo.Clear();
                TxtSRefNo.Clear();
                EnterLeave();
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

        private void button1_Click_1(object sender, EventArgs e)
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
            if (txtsAccname.Text == "Press F1 For Help")
            {
                txtsAccname.Text = "";
            }
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
            }
            if (TxtSPartyName.Text == "Press F1 For Help")
            {
                TxtSPartyName.Text = "";
            }
            if (TxtSRefNo.Text == "Press F1 For Help")
            {
                TxtSRefNo.Text = "";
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
            if (txtsAccname.Text == "")
            {
                txtsAccname.ForeColor = Color.Gray;
                txtsAccname.Text = "Press F1 For Help";
                this.txtsAccname.Leave += new System.EventHandler(this.txtsAccname_Leave);
                this.txtsAccname.Enter += new System.EventHandler(this.txtsAccname_Enter);
            }
            if (TxtSRefNo.Text == "")
            {
                TxtSRefNo.ForeColor = Color.Gray;
                TxtSRefNo.Text = "Press F1 For Help";
                this.TxtSRefNo.Leave += new System.EventHandler(this.TxtSRefNo_Leave);
                this.TxtSRefNo.Enter += new System.EventHandler(this.TxtSRefNo_Enter);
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

        private void TxtBillNo_Enter(object sender, EventArgs e)
        {
            TxtBillNo.SelectAll();
        }

        private void TxtBillAmt_Enter(object sender, EventArgs e)
        {
            TxtBillAmt.SelectAll();
        }

        private void TxtShipDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtShipDate);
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

        private void DTPShip_ValueChanged(object sender, EventArgs e)
        {
            TxtShipDate.Text = Convert.ToDateTime(DTPShip.Text).ToString("dd/MM/yyyy");
        }

        private void txtRoundOff_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtRoundOff.Text), e);
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRoundOff_Leave(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
            }
        }

        private void txtRoundOff_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
            }
        }

        private void cboRoundOff_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void cboRoundOff_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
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

        private void TxtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "ImportPurchaseBillLastVoucher", "");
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
                        Dt = BL.SelectNarration("", "ImportPurchasBillLastLedger", Acccode);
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

        //private void CmbAttachement_SelectedIndexChanged(object sender, EventArgs e)
        //{
        //    if (CmbAttachement.Text == "Attachement")
        //    {
        //        panelAttach.Visible = true;
        //        grdAttachement.Visible = true;
        //    }
        //    else
        //    {
        //        panelAttach.Visible = false;
        //        grdAttachement.Visible = false;
        //    }

        //}

        private void TxtPartyCode_Validated(object sender, EventArgs e)
        {
            if (TxtPartyCode.Text != "")
            {
                Btn1.Visible = true;
            }
            else
            {
                Btn1.Visible = true;
            }

        }

        private void grdAttachement_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    if (grdAttachement.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Attachment");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void grdAttachement_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(grdAttachement, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if ((int)e.KeyCode == (int)Keys.F1)
                    {
                       
                            if (grdAttachement.CurrentCell.ColumnIndex == 0)
                            {
                                Callsearch("Attachment");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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
                    if (grdAttachement.RowCount > 1)
                    {
                        SW.STRowDelete(grdAttachement);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAccount.Rows.Insert(grdAttachement.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(grdAttachement);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void grdAttachement_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    
                        Callsearch("Attachment");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillImportGST");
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

        private void grdAttachement_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(grdAttachement);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void grdAttachement_Enter(object sender, EventArgs e)
        {
            labelinsert.Visible = true;
            labldelete.Visible = true;
        }

        private void Btn1_Click(object sender, EventArgs e)
        {
            panelAttach.Visible = true;
            panelAttach.BringToFront();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            panelAttach.Visible = false;
        }
        private void SubTotal1()
        {
            Double Amount,MatCost=0.0000;

            Double Amt1;

            Amount = 0;
            Amt1 = 0;

            MatCost = 0;
            for (int i = 0; i < grdAttachement.RowCount - 1; i++)
            {

                Amount = Amount + Convert.ToDouble(grdAttachement.Rows[i].Cells[4].Value);
                MatCost = MatCost + Convert.ToDouble(grdAttachement.Rows[i].Cells[5].Value);

            }
            Txttotal.Text = Amount.ToString();
            TxtAmount.Text = Amount.ToString();
            txtTotalMaterCostOtherCharges.Text = MatCost.ToString();
            //Amt1 = Convert.ToDouble(TxtAmount.Text) + Convert.ToDouble(TxtBillAmt.Text);
            //TxtmatCost.Text = Amt1.ToString();
        }

        private void grdAttachement_Leave(object sender, EventArgs e)
        {
            SubTotal1();
            labelinsert.Visible = false;
            labldelete.Visible = false;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
            DataTable DtData4 = new DataTable();

            DtData4.Columns.Add(new DataColumn("PurchaseNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VoucherDate", typeof(string)));
            DtData4.Columns.Add(new DataColumn("PartyCode", typeof(string)));
            DtData4.Columns.Add(new DataColumn("PartyName", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VoucherAmount", typeof(string)));
            DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataRow DRow4 = null;
            for (int i = 0; i < grdAttachement.RowCount - 1; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["PurchaseNo"] = Convert.ToString(com);
                DRow4["VoucherNo"] = Convert.ToString(grdAttachement.Rows[i].Cells[0].Value);
                DRow4["VoucherDate"] = Convert.ToString(grdAttachement.Rows[i].Cells[1].Value);
                DRow4["PartyCode"] = Convert.ToString(grdAttachement.Rows[i].Cells[2].Value);
                DRow4["PartyName"] = Convert.ToString(grdAttachement.Rows[i].Cells[3].Value);
                DRow4["VoucherAmount"] = Convert.ToString(grdAttachement.Rows[i].Cells[4].Value);
                DRow4["SlNo"] = Convert.ToInt32(i + 1);
                DtData4.Rows.Add(DRow4);
            }

            DtAllocate6 = DtData4;
            //DtAllocate6 = DtData4;
            panelAttach.Visible = false;
            SubTotal1();
        }

        private void panelAttach_Paint(object sender, PaintEventArgs e)
        {

        }

        private void grdAttachement_Validated(object sender, EventArgs e)
        {
            SubTotal1();
        }

        private void grdAttachement_Validating(object sender, CancelEventArgs e)
        {
            SubTotal1();
        }

        private void grdAttachement_Validated_1(object sender, EventArgs e)
        {
            SubTotal1();
        }

        private void grdAttachement_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            SubTotal1();
        }

        private void grdAttachement_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private void SubTotal2()
        {
            //if (TxtBillAmt.Text != "")
            //{
            //    Double Amt1;
            //    Amt1 = 0;
            //    Amt1 = Convert.ToDouble(TxtAmount.Text) + Convert.ToDouble(TxtBillAmt.Text);
            //    TxtmatCost.Text = Amt1.ToString();
            //}
        }

        private void TxtBillAmt_Validated(object sender, EventArgs e)
        {
            SubTotal2();
        }

        private void TxtBillAmt_Leave(object sender, EventArgs e)
        {
            SubTotal2();
        }
        private void groupBox3_Enter(object sender, EventArgs e)
        {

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
                                    for (int i = 0; i < GrdBill.RowCount - 1; i++)
                                    {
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

                                                MainCode = Convert.ToString(GrdBill.Rows[i].Cells[13].Value);
                                                amount = Convert.ToDouble(GrdBill.Rows[i].Cells[12].Value);

                                                for (int j = 0; j < 3; j++)
                                                {
                                                    if (j == 0)
                                                    {
                                                        strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode); 
                                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                        GSTName = "IGST";
                                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells[20].Value);
                                                    }
                                                    else if (j == 1)
                                                    {
                                                        strAccCode = SW.SWGet_Name("AccCode5", "Tbl_TaxMaster", "TaxCode", MainCode); 
                                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                        GSTName = "Cess";
                                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells[22].Value);
                                                    }
                                                    else
                                                    {
                                                        strAccCode = SW.SWGet_Name("AccCode6", "Tbl_TaxMaster", "TaxCode", MainCode); 
                                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                        GSTName = "Custom Duty";
                                                        amount = Convert.ToDouble(GrdBill.Rows[i].Cells[16].Value)+Convert.ToDouble(GrdBill.Rows[i].Cells[17].Value)+Convert.ToDouble(GrdBill.Rows[i].Cells[18].Value);
                                                    }
                                                    if (strAccCode != "" && amount > 0)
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
                                            if (Account.AccCode != "")
                                            {
                                                DRow10 = DtAccountDetGST.NewRow();
                                                DRow10["AccountCode"] = Account.AccCode;
                                                DRow10["AccountNAme"] = Account.AccName;
                                                DRow10["Credit"] = Account.MainGroup;
                                                DRow10["Debit"] = Account.Value;
                                                DtAccountDetGST.Rows.Add(DRow10);
                                            }
                                            intCount = intCount + 1;
                                        }
                                    }
                                    Double Custom = 0.00;
                                    if (DtAccountDetGST.Rows.Count > 0)
                                    {
                                        for (int k = 0; k < DtAccountDetGST.Rows.Count; k++)
                                        {
                                            Custom = Custom + Convert.ToDouble(DtAccountDetGST.Rows[k]["Debit"].ToString());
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
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "TO";
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                            }
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = Custom.ToString();
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                            }
                                        }
                                        else if (DtAccountDetGST.Rows.Count == 3)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = Custom.ToString();
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                            }
                                            GrdAccount.Rows.Add();
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "To";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = Custom.ToString();
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = DtAccountDetGST.Rows[1]["Debit"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                            }
                                        }
                                        else if (DtAccountDetGST.Rows.Count == 4)
                                        {
                                            GrdAccount.Rows[e.RowIndex].Cells[1].Value = DtAccountDetGST.Rows[0]["AccountCode"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[2].Value = DtAccountDetGST.Rows[0]["AccountNAme"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[3].Value = DtAccountDetGST.Rows[0]["Debit"].ToString();
                                            GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                            GrdAccount.Rows.Add();
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[1]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[1]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = Custom.ToString();
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[3].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 1].Cells[4].Value = "0.00";
                                            }
                                            GrdAccount.Rows.Add();
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = Custom.ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = "0.00";
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[1].Value = DtAccountDetGST.Rows[2]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[2].Value = DtAccountDetGST.Rows[2]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[e.RowIndex + 2].Cells[4].Value = DtAccountDetGST.Rows[2]["Debit"].ToString();
                                            }
                                            GrdAccount.Rows.Add();
                                            if (DtAccountDetGST.Rows[1]["Credit"].ToString() == "Custom Duty")
                                            {
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[4].Value = Custom.ToString();
                                            }
                                            else
                                            {
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[e.ColumnIndex].Value = "BY";
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[1].Value = DtAccountDetGST.Rows[3]["AccountCode"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[2].Value = DtAccountDetGST.Rows[3]["AccountNAme"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[3].Value = DtAccountDetGST.Rows[3]["Debit"].ToString();
                                                GrdAccount.Rows[e.RowIndex + 3].Cells[4].Value = "0.00";
                                            }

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
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {

                                int intRowNo = e.RowIndex;
                                //GrdAccount.Rows.Add();
                                intRowNo = intRowNo + 1;
                                //GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                //GrdAccount.Rows[intRowNo].Cells[1].Value = "A00038";
                                //GrdAccount.Rows[intRowNo].Cells[2].Value = "CUSTOMS DUTY";
                                //GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                //GrdAccount.Rows[intRowNo].Cells[4].Value = Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + +Convert.ToDouble(txtAdddutyAmt.Text);

                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                if (Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[1].Value) != "")
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = "";
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = "";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                }
                                else
                                {
                                    GrdAccount.Rows[e.RowIndex].Cells[1].Value = TxtPartyCode.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[2].Value = TxtPartyName.Text;
                                    GrdAccount.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[e.RowIndex].Cells[4].Value = Convert.ToDouble(txtTotalSerValue.Text);
                                }


                                //double dblgrandtotal = 0;
                                //dblgrandtotal = Convert.ToDouble(txtCusDutyAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtCusCessAmt.Text) + Convert.ToDouble(txtCusShAmt.Text) + Convert.ToDouble(txtCessAmt.Text) + Convert.ToDouble(txtShAmt.Text) + +Convert.ToDouble(txtAdddutyAmt.Text);
                                //GrdAccount.Rows[0].Cells[3].Value = dblgrandtotal.ToString();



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

        private void txtTotalMaterCostOtherCharges_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        private void GrdSupplierPayment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdSupplierPayment.Rows[e.RowIndex].Cells[5].Value);
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text));//GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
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
                Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", GrdAccount.CurrentRow.Cells[1].Value.ToString(), "", GrdSupplierPayment.CurrentRow.Cells[1].Value.ToString());
                if (Dt.Rows.Count > 0)
                {
                    MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                    GrdSupplierPayment.CurrentRow.Cells[1].Value = "";
                }

            }
        }

        private void GrdSupplierPayment_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //LblRowInsert.Visible = false;
        }

        private void GrdSupplierPayment_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                GrdSupplierPayment.Rows[e.RowIndex].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[e.RowIndex].Cells[4].Value;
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
                        GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                    }
                }


                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
                }


                CallSubTotal();
                CalculateDifference();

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
                if (string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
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
                            GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;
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
                    GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = SW.AutoAdjustBillRef(Convert.ToDouble(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value), Convert.ToDouble(txtAmount), Convert.ToDouble(TxtTotalAmount1.Text)); //GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[4].Value;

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

                    if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";
                    if (txtAmount == "") txtAmount = "0.00";
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value)))
                    {
                        if ((Convert.ToDouble(TxtTotalAmount1.Text) > Convert.ToDouble(txtAmount)))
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

        private void GrdSupplierPayment_Validated(object sender, EventArgs e)
        {
            CallSubTotal();
            CalculateDifference();
        }
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string AccCode = Convert.ToString(GrdAccount.Rows[CurrentRow].Cells[1].Value);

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
        private bool InnerGridChk()
        {
            bool ChkQty = true;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                double Amount = 0.00;
                string AccCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                if (Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value) > 0)
                {
                    Flag_D_C_BR = 0;
                    Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                }
                else if (Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value) > 0)
                {
                    Flag_D_C_BR = 1;
                    Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
                }

                int intCount = DtDataBills.Rows.Count;
                double totalamount = 0, CrTotal = 0, dblTotal = 0, NewReffTotal = 0, NewReffDebitTotal = 0;

                DataTable dts = new DataTable();
                if (Convert.ToString(GrdAccount.Rows[i].Cells[1].Value) != TxtPartyCode.Text)
                {
                    String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GrdAccount.Rows[i].Cells[1].Value));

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

                        // totalamount = (((dblTotal - CrTotal) + NewReffTotal) - NewReffDebitTotal);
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

            }
        EndSt:
            return ChkQty;
        }
        private void BtnBillSave_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[CurrentRow].Cells[1].Value)))
            {
                MessageBox.Show("Check Main Grid Account Code", SW.strCompanyName);
                return;
            }

            //txtAmount.Text = TxtTotalAmount1.Text;
            if (Convert.ToDouble(txtAmount) == Convert.ToDouble(TxtTotalAmount1.Text))
            {
                InnerDataDel(DtDataBills);

                for (int i = 0; i < GrdSupplierPayment.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdSupplierPayment.Rows[i].Cells[6].Value) > 0)
                    {
                        DRowBill = DtDataBills.NewRow();
                        DRowBill["VoucherNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                        DRowBill["AccCode"] = GrdAccount.Rows[CurrentRow].Cells[1].Value.ToString();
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
                        DRowBill["BillType"] = SW.SWGet_Name("voucher", "Tbl_VoucherType", "voucherName", Convert.ToString(GrdSupplierPayment.Rows[i].Cells[12].Value));

                        DRowBill["DueDays"] = Convert.ToInt32(GrdSupplierPayment.Rows[i].Cells[13].Value);
                        DRowBill["RowNo"] = GrdAccount.Rows[CurrentRow].Index.ToString();
                        DRowBill["SlNo"] = Convert.ToInt32(i + 1);
                        DtDataBills.Rows.Add(DRowBill);
                        DtAllocateBills = DtDataBills;
                    }
                }




                GrpBills.Visible = false;
                if (Convert.ToString(GrdAccount.Rows[CurrentRow].Cells[0].Value) == "BY")
                {
                    GrdAccount.Rows[CurrentRow].Cells[3].Value = txtAmount;
                }
                else
                {
                    GrdAccount.Rows[CurrentRow].Cells[4].Value = txtAmount;
                }
                GrdAccount.Rows[CurrentRow].Cells[4].Selected = true;
                GrdAccount.CurrentCell = GrdAccount.Rows[CurrentRow].Cells[4];

                SW.SWGridLastColRowGen(GrdAccount, 0, 13);
                CurrentRow = GrdAccount.CurrentRow.Index;
                GrdAccount.Focus();

            }
            else
            {
                MessageBox.Show("Bill Amount is MisMatch", SW.strCompanyName);
            }
        }

        private void BtnBillCancel_Click(object sender, EventArgs e)
        {
            GrpBills.Visible = false;
        }

 
    }
}