using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmPurchasereturn : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();
        int _intIncNo, Incno;

        String StrAction, ErrorResult, TmpInc;
        DataTable DtData2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow1, DRow2;
        String Invoice = "Invoice";
        DataTable dt = new DataTable();
        DataTable Ds = new DataTable();
        private ReportDocument RptOut;
        String CustOrdNo, CustOrdDate, TariffNo = "";
        int i;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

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

        public frmPurchasereturn()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
                   
        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                        FrmV.ShowDialog(this);
                    }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    
        private void frmInvoice_Load(object sender, EventArgs e)
        {
            try
            {
                //CodeGen();

                GridInvoice.Enabled = true;
                SW.SetFunctionalrights("Marketing", "Purchase Return");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCustCode.Focus();
                TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                WaterMark();
                new FormBorderizer(this.Controls);
                txtTCSPer.Text = "0.00";

                GridInvoice.Cols[4].Editor = this.textBox11;
                GridInvoice.Cols[6].Editor = this.textBox3;
                GridInvoice.Cols[8].Editor = this.textBox1;
                GridInvoice.Cols[11].Editor = this.textBox2;
                GridInvoice.Cols[13].Editor = this.textBox14;
                GridInvoice.Cols[17].Editor = this.textBox16;
                GridInvoice.Cols[19].Editor = this.textBox4;
                GridInvoice.Cols[15].Editor = this.textBox5;
                SW.SWRowHeaderNocomp(GrdType);
                SW.SWRowHeaderNocomp(GridInvoice);
            
                TxtLocationCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_PurchaseReturnHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtInvNo.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
                TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
                InsertTable(StrFlagtype);
            }
        }

        private void Digit()
        {
            if (TxtDiscount.Text == "") TxtDiscount.Text = "0.00";
            if (TxtEdAmt.Text == "") TxtEdAmt.Text = "0.00";
            if (TxtTaxAmt.Text == "") TxtTaxAmt.Text = "0.00";
            if (TxtAmoramt.Text == "") TxtAmoramt.Text = "0.00";
            if (TxtPackAmt.Text == "") TxtPackAmt.Text = "0.00";
            if (TxtGrand.Text == "") TxtGrand.Text = "0.00";
            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
            if (TxtRndAmt.Text == "") TxtRndAmt.Text = "0.00";
            if (TxtSubTot.Text == "") TxtSubTot.Text = "0.00";
            if (TxtGrand.Text == "") TxtGrand.Text = "0.00";
            if (TxtAssValue.Text == "") TxtAssValue.Text = "0.00";
            if (TxtDisAmt.Text == "") TxtDisAmt.Text = "0.00";
            if (TxtSerTaxAmt.Text == "") TxtSerTaxAmt.Text = "0.00";
            if (TxtAssValue.Text == "") TxtAssValue.Text = "0.00";
            if (txtTCSPer.Text == "") txtTCSPer.Text = "0.00";
            if (txtTcsAmount.Text == "") txtTcsAmount.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
        }

        public void DisplayHeaderTable(String InvoiceNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.Purchaseselect(InvoiceNo, "SelectHd","","","","","","","","");              
                if(DS.Rows.Count>0)
                {

                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                        string[] sps;
                        sps = InvoiceNo.Split("/".ToCharArray());
                        TxtInvNo.Text = Convert.ToString(sps[0].Substring(TxtLocationCode.TextLength , 4));
                  
                    TxtAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["PurchaseReturnDate"]) == "")
                    {
                        TxtInvDt.Text = "";
                    }
                    else
                    {
                        TxtInvDt.Text = (Convert.ToDateTime(DS.Rows[0]["PurchaseReturnDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = DS.Rows[0]["VendorCode"].ToString();
                    TxtCustName.Text = DS.Rows[0]["PartyName"].ToString();

                    TxtPreparation.Text = DS.Rows[0]["DatetimePrepare"].ToString();
                    TxtRemovalTime.Text = DS.Rows[0]["datetimeRemoval"].ToString();
                    TxtVehNo.Text = DS.Rows[0]["VehicleNo"].ToString();
                    TxtCredit.Text = DS.Rows[0]["CreditDays"].ToString();
                    TxtTariffNo.Text = DS.Rows[0]["TariffNo"].ToString();
                    if (Convert.ToString(DS.Rows[0]["PaymentdueOn"]) == "")
                    {
                        TxtPayment.Text = "";
                    }
                    else
                    {
                        TxtPayment.Text = (Convert.ToDateTime(DS.Rows[0]["PaymentdueOn"]).ToString("dd/MM/yyyy"));
                    }
                    TxtAgainst.Text = DS.Rows[0]["AgainstForm"].ToString();
                    TxtRemarks.Text = DS.Rows[0]["Remarks"].ToString();
                    TxtDescripe.Text = DS.Rows[0]["NoOfDecription"].ToString();
                    TxtDiscount.Text = DS.Rows[0]["DiscountPer"].ToString();
                    TxtDisAmt.Text = DS.Rows[0]["DiscountAmount"].ToString();
                    TxtPackAmt.Text = DS.Rows[0]["Packing"].ToString();

                    TxtEdAmt.Text = DS.Rows[0]["ExciseDutyTotal"].ToString();
                    TxtTaxAmt.Text = DS.Rows[0]["SalesTaxTotal"].ToString();
                    TxtSerTaxAmt.Text = DS.Rows[0]["ServiceTaxTotal"].ToString();
                    TxtSubTot.Text = DS.Rows[0]["SubTotal"].ToString();
                    TxtAssValue.Text = DS.Rows[0]["AssValue"].ToString();
                    TxtNetTot.Text = DS.Rows[0]["NetAmount"].ToString();
                    TxtRndAmt.Text = DS.Rows[0]["RoundAmount"].ToString();

                    TxtGrand.Text = DS.Rows[0]["GrandTotal"].ToString();
                 
                    TxtPaymentTerms.Text = DS.Rows[0]["PaymentTerms"].ToString();
                    TxtModeOfTransport.Text = DS.Rows[0]["ModeOfTransport"].ToString();
                  
                   
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtTaxTotal.Text = DS.Rows[0]["TotalAmount"].ToString();
                  
                    txtTCSPer.Text = DS.Rows[0]["TCSPer"].ToString();
                    txtTcsAmount.Text = DS.Rows[0]["TCSAmount"].ToString();
                    TxtSBcessAmount.Text = DS.Rows[0]["SBCesstaxTotal"].ToString();
                    TxtFreight.Text = DS.Rows[0]["Freight"].ToString();
                    TxtOtherCharges.Text = DS.Rows[0]["OtherCharges"].ToString();
                    ChkRound.Checked = Convert.ToBoolean(DS.Rows[0]["Roundoff"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String InvoiceNo)
        {
            try
            {
                DataTable DS = new DataTable();
                GridInvoice.Rows.Count = 1;
                DS = BL.Purchaseselect(InvoiceNo, "SelectDt", "", "", "", "", "", "", "", "");  
                int row = DS.Rows.Count;
                if (row>0)
                {
                 
                    for(int  i=0;i<row;i++)
                    {
                        GridInvoice.Rows.Add();
                       
                        GridInvoice[i + 1, 1] = DS.Rows[i]["PartCode"].ToString();
                        GridInvoice[i + 1, 2] = DS.Rows[i]["CustomerPartNo"].ToString();
                        GridInvoice[i + 1, 3] = DS.Rows[i]["ItemName"].ToString();
                        GridInvoice[i + 1, 22] = DS.Rows[i]["DrawingNo"].ToString();
                        GridInvoice[i + 1, 4] = DS.Rows[i]["Qty"].ToString();
                        GridInvoice[i + 1, 5] = DS.Rows[i]["Uom"].ToString();
                        GridInvoice[i + 1, 6] = DS.Rows[i]["Rate"].ToString();
                        GridInvoice[i + 1, 7] = DS.Rows[i]["Amount"].ToString();
                        GridInvoice[i + 1, 8] = DS.Rows[i]["EDPer"].ToString();
                        GridInvoice[i + 1, 9] = DS.Rows[i]["EDAmt"].ToString();
                        GridInvoice[i + 1, 10] = DS.Rows[i]["TaxType"].ToString();
                        GridInvoice[i + 1, 11] = DS.Rows[i]["TaxPer"].ToString();
                        GridInvoice[i + 1, 12] = DS.Rows[i]["TaxAmt"].ToString();
                        GridInvoice[i + 1, 13] = DS.Rows[i]["SerTaxPer"].ToString();
                        GridInvoice[i + 1, 14] = DS.Rows[i]["SerTaxAmt"].ToString();
                        GridInvoice[i + 1, 15] = DS.Rows[i]["SBCessPer"].ToString();
                        GridInvoice[i + 1, 16] = DS.Rows[i]["SBCessAmount"].ToString();
                        GridInvoice[i + 1, 17] = DS.Rows[i]["PackPer"].ToString();
                        GridInvoice[i + 1, 18] = DS.Rows[i]["PackAmt"].ToString();
                        GridInvoice[i + 1, 19] = DS.Rows[i]["ForwardingPer"].ToString();
                        GridInvoice[i + 1, 20] = DS.Rows[i]["ForwardingAmt"].ToString();
                        GridInvoice[i + 1, 21] = DS.Rows[i]["TotalAmount"].ToString();

                    }
                    SW.SWRowHeaderNocomp(GridInvoice);
                    CalTotal();
                    SubTotal();
                    CalculateNetTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private bool ChkInnerStockCheck()
        {
            bool Chk = true;
            DataTable FinalJob = new DataTable();
            DataRow DRow;
            FinalJob.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("PartyCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("Qty", typeof(Double)));

            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                DRow = FinalJob.NewRow();
                DRow["ItemCode"] = Convert.ToString(GridInvoice[i + 1, 1]);
                DRow["LocationCode"] = TxtLocationCode.Text;
                DRow["PartyCode"] = TxtCustCode.Text;
                DRow["Qty"] = Convert.ToDouble(GridInvoice[i + 1, 4]);
                FinalJob.Rows.Add(DRow);
            }
            DataTable Dt = new DataTable();
            Dt = BL.DataTableCheck("PurchaseReturnCheckStock", StrAction, TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text, FinalJob);
            string TagValue = "False";
            bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("Flag").Equals(TagValue)).Count() > 0;
            if (exists)
            {
                Chk = false;
                return false;
            }
            return Chk;
        }
   
        private void InsertTable(String Type)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EDPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EDAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TaxType", typeof(String)));
            DtData.Columns.Add(new DataColumn("TaxPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TaxAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SerTaxPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SerTaxAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PackPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PackAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ForwardingPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ForwardingAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("DrawingNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SBCessPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SBCessAmount", typeof(Double)));

            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["InvoiceNo"] = Convert.ToString("");
                DRow["PartCode"] = Convert.ToString(GridInvoice[i + 1, 1]);
                DRow["Qty"] = Convert.ToDouble(GridInvoice[i + 1, 4]);
                DRow["Rate"] = Convert.ToDouble(GridInvoice[i + 1, 6]);
                DRow["Amount"] = Convert.ToDouble(GridInvoice[i + 1, 7]);
                DRow["EDPer"] = Convert.ToDouble(GridInvoice[i + 1, 8]);
                DRow["EDAmt"] = Convert.ToDouble(GridInvoice[i + 1, 9]);
                DRow["TaxType"] = Convert.ToString(GridInvoice[i + 1, 10]);
                DRow["TaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 11]);
                DRow["TaxAmt"] = Convert.ToDouble(GridInvoice[i + 1, 12]);
                DRow["SerTaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 13]);
                DRow["SerTaxAmt"] = Convert.ToDouble(GridInvoice[i + 1, 14]);
                DRow["SBCessPer"] = Convert.ToDouble(GridInvoice[i + 1, 15]);
                DRow["SBCessAmount"] = Convert.ToDouble(GridInvoice[i + 1, 16]);
                DRow["PackPer"] = Convert.ToDouble(GridInvoice[i + 1, 17]);
                DRow["PackAmt"] = Convert.ToDouble(GridInvoice[i + 1, 18]);
                DRow["ForwardingPer"] = Convert.ToDouble(GridInvoice[i + 1, 19]);
                DRow["ForwardingAmt"] = Convert.ToDouble(GridInvoice[i + 1, 20]);
                DRow["TotalAmount"] = Convert.ToDouble(GridInvoice[i + 1, 21]);
                DRow["DrawingNo"] = Convert.ToString(GridInvoice[i + 1, 22]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (StrAction == "Save")
            {
                CodeGen();
            }
            string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
            if (ChkInnerStockCheck() == false)
            {
                MessageBox.Show("Stock Quantity mismatch", MdlAuto.StrComputerName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string EDAmtWord = "", NetAmtWord = "", RndAmtWord = "", TaxAmtWord = "", SerTaxAmtWord = "", TotTaxAmt = "";

            if (TxtEdAmt.Text != "0.00")
            {
                EDAmtWord = SW.SWAmtToWord(TxtEdAmt.Text);
            }
            if (TxtNetTot.Text != "0.00")
            {
                NetAmtWord = SW.SWAmtToWord(TxtNetTot.Text);
            }
            if (TxtTaxAmt.Text != "0.00")
            {
                TaxAmtWord = SW.SWAmtToWord(TxtTaxAmt.Text);
            }
            if (TxtSerTaxAmt.Text != "0.00")
            {
                SerTaxAmtWord = SW.SWAmtToWord(TxtSerTaxAmt.Text);
            }
            if (TxtRndAmt.Text != "0.00")
            {
                RndAmtWord = SW.SWAmtToWord(TxtRndAmt.Text);
            }

            DtInsert = BL.InsertPurchaseReturn(com.ToString(), TxtInvDt.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtCustCode.Text, TxtPreparation.Text, TxtRemovalTime.Text,
                TxtVehNo.Text, TxtCredit.Text, TxtTariffNo.Text, TxtPayment.Text, TxtAgainst.Text,
            TxtRemarks.Text, TxtDescripe.Text,
            TxtDiscount.Text, TxtDisAmt.Text, TxtPackAmt.Text, TxtEdAmt.Text, TxtTaxAmt.Text, TxtSerTaxAmt.Text, TxtSubTot.Text,
            TxtAssValue.Text, TxtNetTot.Text, TxtRndAmt.Text, TxtGrand.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), EDAmtWord.ToString(), NetAmtWord.ToString(), TaxAmtWord.ToString(),
            SerTaxAmtWord.ToString(), TotTaxAmt.ToString(), Type, DtAllocate, TxtPaymentTerms.Text, TxtModeOfTransport.Text, RndAmtWord.ToString(),
             TxtLocationCode.Text, TxtTaxTotal.Text, txtTCSPer.Text, txtTcsAmount.Text, TxtSBcessAmount.Text, TxtOtherCharges.Text, TxtFreight.Text, Convert.ToInt16(ChkRound.Checked));

            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
               

                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
             
                SW.SWCntrlsClear(this);
                TxtboxClear();
                SW.SetFunctionalrights("Marketing", "Purchase Return");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
              
                GridInvoice.Rows.Count = 1;
                GridInvoice.Rows.Count = 2;
             
                TxtLocationCode.Focus();
                TxtInvDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
             
                GridInvoice.AllowEditing = true;
                TxtCustCode.Enabled = true;

                //CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtCustCode.Clear();
                        TxtCustName.Clear();
                        GridInvoice.Rows.Count = 1;
                        GridInvoice.Rows.Count = 2;
                        break;

                    case "Invoice":
                        TxtSInvoice.Text = FrmViewNew.listvar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        TxtCredit.Text = SW.SWGet_Name("CreditDays", "Tbl_VendorHd", "PartyCode", FrmViewNew.listvar);
                        DateTime Date = Convert.ToDateTime(SW.SWDateNow());
                        double Creditdays = 0.00;
                        double.TryParse(TxtCredit.Text, out Creditdays);
                        Date = Date.AddDays(Creditdays);
                        TxtPayment.Text = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                     
                        TxtTariffNo.Clear();
                        GridInvoice.Rows.Count = 1;
                        GridInvoice.Rows.Count = 2;
                        break;

                    case "Supplier":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        GridInvoice.Rows.Count = 1;
                        GridInvoice.Rows.Count = 2;

                        GridInvoice[1, 4] = "0.00";
                        GridInvoice[1, 6] = "0.00";
                        GridInvoice[1, 8] = "0.00";
                        GridInvoice[1, 11] = "0.00";
                        GridInvoice[1, 13] = "0.00";
                        GridInvoice[1, 15] = "0.00";
                        GridInvoice[1, 17] = "0.00";
                        GridInvoice[1, 19] = "0.00";
                        SW.SWRowHeaderNocomp(GridInvoice);
                    break;

                    case "Part":
                        int RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 1))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice[RowCount - 1, 1] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 2] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 22] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 4] = "0.00";
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "PurchaseRet":
                        RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReaptedTwo(GridInvoice, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice.Rows.Add();
                            GridInvoice[RowCount - 1, 1] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 2] = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount - 1, 14] = FrmViewNew.ListSubVar4;
                        }
                        else
                        {
                            MessageBox.Show("DC No & Material Code Already Exists", SW.strCompanyName);
                        }
                        
                            DataTable dt1 = new DataTable();
                            if (GridInvoice.Rows.Count - 1 == 1)
                            {
                                dt1 = BL.GetSupplierEdInvoice1("Ed", TxtCustCode.Text, FrmViewNew.ListSubVar1);
                            }
                            else
                            {
                                TxtDiscount.Text = "0.00";
                            }
                        
                        break;

                    case "General":
                        RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice.Rows.Add();
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 12] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "Filter1":
                        TxtSInvoice.Text = FrmViewNew.listvar;
                        TxtSInvoice.ForeColor = Color.Black;
                        break;

                    case "Filter2":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        TxtSCustCode.ForeColor = Color.Black;
                        break;

                    case "Filter3":
                        TxtSPartNo.Text = FrmViewNew.listvar;
                        TxtSPartNo.ForeColor = Color.Black;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                int CurrentRow = GridInvoice.Row;
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;   
                    case "Customer":
                        SW.SWComSearch("MarketingCallsearch", "INVCUST", "Customer", "", "", "", "", "", "", "", "", "");
                        break;

                    case "Part":
                        SW.SWComSearch("MarketingCallsearch", "PurchaseReturnPart", "Part", "", TxtCustCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Jobcard":

                            SW.SWComSearch("MarketingCallsearch", "INVJOBCARD", "Jobcard", TxtCustCode.Text, Convert.ToString(GridInvoice[CurrentRow, 9]), "", "", "", "", "", "", "");
                        
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "PurchaseFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "PurchaseFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSInvoice.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter3":
                        SW.SWComSearch("MarketingCallsearch", "PurchaseFILTER3", "Filter3", MdlAuto.StrAccYear, TxtSInvoice.Text, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Supplier":
                        SW.SWComSearch("MarketingCallsearch", "PurchsaeReurnSUPplier", "Supplier", "", "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
               
        private void TxtboxClear()
        {
            TxtEdAmt.Text = "";
            TxtSerTaxAmt.Text = "";
            TxtTaxAmt.Text = "";
        }

        private void GridInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                bool saas = GridInvoice.AllowEditing;

                if (GridInvoice.RowSel >= 1)
                {
                    if (GridInvoice.MouseRow > 0)
                    {
                        if (e.KeyCode == Keys.Enter)
                        {
                            e.SuppressKeyPress = true;
                        }
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GridInvoice.ColSel == 1)
                            {
                                Callsearch("Part");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                                FrmV.ShowDialog(this);
                            }
                        }

                        if (e.KeyCode == Keys.F2)
                        {
                            if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                SW.C1RowDeleteNew(GridInvoice);
                                SW.SWRowHeaderNocomp(GridInvoice);
                                CalTotal();
                                CalculateNetTotal();
                            }
                        }
                        else if (e.KeyCode == Keys.F3)
                        {
                            SW.C1RowInsert(GridInvoice);
                            SW.SWRowHeaderNocomp(GridInvoice);
                        }
                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(GridInvoice, GridInvoice.Cols.Count, 13);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtDiscount.Text), e);
                if (TxtDiscount.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtDiscount.Text)))
                    {
                        TxtDiscount.Text = "";
                        TxtDiscount.Text = "";
                        TxtDiscount.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalTotal()
        {
            try
            {
                Digit();
                Double _Qty, _AmorQty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
                _SerTaxper, _SerTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00, _TotTaxAmt = 0.00;
                _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
                Double OverTaxAmt = 0.00, OverPackAmt = 0.00, CBCessPer = 0.00, CBCessAmt = 0.00, TotalCBCessAmt=0.00;
                Double _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
                _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
                check();
                for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                {
                    _Qty = Convert.ToDouble(GridInvoice[i + 1, 4]);
                    _Rate = Convert.ToDouble(GridInvoice[i + 1, 6]);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    GridInvoice[i + 1, 7] = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 7]);
                    _TotAmt = _TotAmt + _GridAmount;


                    if (Convert.ToString(GridInvoice[i + 1, 17]) != null || Convert.ToString(GridInvoice[i + 1, 17]) != "")
                    {
                        _PFPer = Convert.ToDouble(GridInvoice[i + 1, 17]);
                        _PFAmt = _PFPer * (_Qty);
                        GridInvoice[i + 1, 18] = _PFAmt.ToString("0.00");
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 19]) != null || Convert.ToString(GridInvoice[i + 1, 19]) != "")
                    {
                        _PFPer = Convert.ToDouble(GridInvoice[i + 1, 19]);
                        _ForwardingAmt = _PFPer * (_Qty);
                        GridInvoice[i + 1, 20] = _ForwardingAmt.ToString("0.00");
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 8]) != null || Convert.ToString(GridInvoice[i + 1, 8]) != "")
                    {
                        _EdPer = Convert.ToDouble(GridInvoice[i + 1, 8]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 8] = "0.00";
                        }
                        else
                        {
                            _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            GridInvoice[i + 1, 9] = _EdAmt.ToString("0.00");
                        }
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 11]) != null || Convert.ToString(GridInvoice[i + 1, 11]) != "")
                    {
                        _TaxPer = Convert.ToDouble(GridInvoice[i + 1, 11]);
                        if (_TaxPer > 100)
                        {
                            MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 11] = "0.00";
                        }
                        else
                        {
                            _TaxAmt = _TaxPer * ((_Amount + AmsAmt + _EdAmt + _PFAmt) / 100);
                            GridInvoice[i + 1, 12] = _TaxAmt.ToString("0.00");
                        }
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 13]) != null || Convert.ToString(GridInvoice[i + 1, 13]) != "")
                    {
                        _SerTaxper = Convert.ToDouble(GridInvoice[i + 1, 13]);
                        if (_SerTaxper > 100)
                        {
                            MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 13] = "0.00";
                        }
                        else
                        {
                            _SerTaxAmt = _SerTaxper * ((_Amount + AmsAmt) / 100);
                            GridInvoice[i + 1, 14] = _SerTaxAmt.ToString("0.00");
                        }
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 15]) != null || Convert.ToString(GridInvoice[i + 1, 15]) != "")
                    {
                        CBCessPer = Convert.ToDouble(GridInvoice[i + 1, 15]);
                        if (CBCessPer > 100)
                        {
                            MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 15] = "0.00";
                        }
                        else
                        {
                            CBCessAmt = CBCessPer * ((_Amount + AmsAmt) / 100);
                            GridInvoice[i + 1, 16] = CBCessAmt.ToString("0.00");
                        }
                    }

                    _TotTaxAmt = _Amount + _EdAmt + _TaxAmt + _SerTaxAmt + _PFAmt + _ForwardingAmt + AmsAmt + CBCessAmt;
                    GridInvoice[i + 1, 21] = _TotTaxAmt.ToString("0.00");

                    TotEDAmt = TotEDAmt + _EdAmt;
                    TotSalesTax = TotSalesTax + _TaxAmt;
                    TotSerTax = TotSerTax + _SerTaxAmt;
                    _TotalAmt = _TotalAmt + _Amount + AmsAmt;
                    OverTaxAmt = OverTaxAmt + _TotTaxAmt;
                    OverPackAmt = OverPackAmt + _PFAmt;
                    _OverForwardingAmt += _ForwardingAmt;
                    TotalCBCessAmt += CBCessAmt;
                }
                TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
                TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
                AssVal = _TotAmt + TotAmsAmt;
                TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
                String a = _TotalAmt.ToString("0.00");
                TxtTaxTotal.Text = OverTaxAmt.ToString("0.00");
                TxtEdAmt.Text = TotEDAmt.ToString("0.00");
                TxtTaxAmt.Text = TotSalesTax.ToString("0.00");
                TxtSerTaxAmt.Text = TotSerTax.ToString("0.00");
                TxtPackAmt.Text = OverPackAmt.ToString("0.00");
                TxtFreight.Text = _OverForwardingAmt.ToString("0.00");
                TxtSBcessAmount.Text = TotalCBCessAmt.ToString("0.00");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalculateNetTotal()
        {
            try
            {
                Digit();
                if (GridInvoice.Rows.Count >= 1)
                {
                    int CurrentRow = GridInvoice.Row;
                    if (CurrentRow >= 1)
                    {

                        if (TxtSubTot.Text != "0.00")
                        {
                            SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                           
                                if (TxtDiscount.Text != "")
                                {
                                    Double DisPer = Convert.ToDouble(TxtDiscount.Text);
                                    Double DisAmt = DisPer * ((Convert.ToDouble(TxtSubTot.Text) + (Convert.ToDouble(TxtAmoramt.Text))) / 100.00);
                                    TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                                }
                                if (txtTCSPer.Text != "")
                                {
                                    Double TcsPer = Convert.ToDouble(txtTCSPer.Text);
                                    Double TcsAmt = TcsPer * ((Convert.ToDouble(TxtTaxTotal.Text)) / 100.00);
                                    txtTcsAmount.Text = STCOM.STRndFormatNo(TcsAmt, 2).ToString();
                                }

                                if (TxtSBcessAmount.Text == "")
                                {
                                    TxtSBcessAmount.Text = "0.0";
                                }

                                Double NetAmt;
                                NetAmt = (Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtAmoramt.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtEdAmt.Text) + Convert.ToDouble(TxtTaxAmt.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + -Convert.ToDouble(TxtDisAmt.Text) + Convert.ToDouble(txtTcsAmount.Text)) + Convert.ToDouble(TxtSBcessAmount.Text);
                                TxtNetTot.Text = Math.Round(NetAmt, 0).ToString("0.00");
                                TxtRndAmt.Text = Math.Round(NetAmt, 0).ToString("0.00");
                                TxtGrand.Text = Math.Round(NetAmt, 0).ToString("0.00");
                            
                           
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscount_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDiscount.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtDiscount.Text)))
                    {
                        TxtDiscount.Text = "";
                        TxtDiscount.Text = "";
                        TxtDiscount.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_Validated(object sender, EventArgs e)
        {
            try
            {               
                SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal()
        {
            check();
            CalTotal();
            //Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            //_TotAmt = 0;
            //for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            //{
            //    _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
            //    _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
            //    _Amount = Convert.ToDouble(_Qty * _Rate);
            //    GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
            //    _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
            //    _TotAmt = _TotAmt + _GridAmount;
            //}
            //TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
            CalculateNetTotal();
        }

        private void GridInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (GridInvoice.RowSel >= 1)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        if (GridInvoice.ColSel == 1)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrandTotal()
        {
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, _AmorQty, AmsRate, AmsAmt, TotAmsAmt, AssVal;
            _TotAmt = 0; AmsAmt = 0; _AmorQty = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                _TotAmt = _TotAmt + _GridAmount;
                _AmorQty = Convert.ToDouble(GridInvoice[i + 1, 18]);
                AmsRate = Convert.ToDouble(GridInvoice[i + 1, 19]);
                AmsAmt = Convert.ToDouble(_AmorQty * AmsRate);
                TotAmsAmt = TotAmsAmt + AmsAmt;
                GridInvoice[i + 1, 20] = AmsAmt;
            }
            TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
            TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
            AssVal = _TotAmt + TotAmsAmt;
            TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
        }

        private void TxtInvDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtInvDt);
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

        private void TxtCustOrdDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }       

        private void frmInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtInvDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }        

       

        private void TxtSerTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        private void CboInvType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInvNo.Text != "")
                {
                    if (StrAction == "Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_InvoiceHd", "InvoiceNo", TxtInvNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtInvNo.Text = "";
                            TxtInvNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                   
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                        FrmV.ShowDialog(this);
                       e.Handled = true;
                    
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtInvNo.Text != "")
                {
                    String strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + Convert.ToString(TxtInvNo.Text + "/" + TxtAccYear.Text) + "')";
                    String StrRptName = "Reports\\Invoice.rpt";
                    FrmRptView frmrep = new FrmRptView(StrRptName, strFormula, "Bt", "", "", 0, "");
                    frmrep.Show();
                }
                else
                {
                    MessageBox.Show("Please select Invoice No", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls2, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label24, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtInvDt.Text != "")
                {
                    if (TxtInvDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtInvDt.Text);
                        TxtInvDt.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
                     
        

        private void TxtDisAmt_Validated(object sender, EventArgs e)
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

        private void txtEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSerTaxAmt_Validated(object sender, EventArgs e)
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

        private void TxtTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackAmt_Validated(object sender, EventArgs e)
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

        private void txtEdAmt_Validated(object sender, EventArgs e)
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

        private void txtCessAmt_Validated(object sender, EventArgs e)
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

        private void txtShCessAmt_Validated(object sender, EventArgs e)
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

        private void TxtTaxAmt_Validated(object sender, EventArgs e)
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

        private void CboInvType_KeyDown(object sender, KeyEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

     
        private void cboTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpreparation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpreparation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtremovaltime_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtremovaltime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubTot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubTot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAssValue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAssValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetTot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetTot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRndAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRndAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmoramt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmoramt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrand_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrand_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSerTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShAmt1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cboTaxType_KeyDown(object sender, KeyEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        private void MainVisibleStatus(String Status, Form Frm)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }             
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
                LblDelRow.Visible = false;
                LblInsRow.Visible = false;                
            }
        }

        private void TxtJobDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcDate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJobPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJobPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobTotal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcdate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcdate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AddTariff()
        {
            if (TxtTariffNo.Text == "")
            {
                TxtTariffNo.Text = SW.DuplicateFilter(TariffNo);
            }
            else
            {
                String TariffHeading;
                TariffHeading = TxtTariffNo.Text + ',' + TariffNo.ToString();
                TxtTariffNo.Text = SW.DuplicateFilter(TariffHeading);
            }
        }



     
        private void GridInvoice_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GridInvoice);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmInvoice_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Purchase Return");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkInvoiceQty()
        {
            int CurrentRow = GridInvoice.RowSel;
            String PartNo, PONo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 1]) == "")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    PONo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                    PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    IssQty = Convert.ToDouble(GridInvoice[CurrentRow, 13]);

                    DataSet DS = new DataSet();
                    DS = BL.SelectInv1("", PartNo, PONo, "", "", "", "", "", "", "Selectviwpo", "", "", "");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    DS = new DataSet();

                    String Invno = (TxtInvNo.Text + "/" + TxtAccYear.Text);
                    DS = new DataSet();
                    DS = BL.SelectInv1(Invno, PartNo, PONo, "", "", "", "", "", "", "selectqty", "", "", "");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            OldQty = 0;
                        }
                        else
                        {
                            OldQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    if (IssQty > StkQty + OldQty)
                    {
                        MessageBox.Show("Invoice Quantity should not be greater than Work Order Quantity ::" + StkQty);
                        GridInvoice[i + 1, 12] = "0.0";
                    }
                }
            }
        }

        private void ChkMaterialQty()
        {
            String MaterialCode;
            Double IssQty, StkQty;
            StkQty = 0; IssQty = 0;
            int CurrentRow = GridInvoice.RowSel;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i+1,2]) == "")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    MaterialCode = Convert.ToString(GridInvoice[CurrentRow,9]);
                    IssQty = Convert.ToDouble(GridInvoice[CurrentRow,13]);

                    DataSet DS = new DataSet();
                    DS = BL.SelectInv1("", MaterialCode, "", "", "", "", "", "", "", "selectmatqty", "", "","");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    if (IssQty > StkQty)
                    {
                        MessageBox.Show("Invoice Quantity should not be greater than Stock Quantity ::" + StkQty);
                        GridInvoice[i + 1, 13] = "0.0";
                    }
                }
            }
        }

        private void ChkInvQty()
        {
            if (GridInvoice.Row >= 1)
            {
                try
                {
                    if (Convert.ToString(GridInvoice[GridInvoice.Row, 1]) != "")
                    {
                        double RejQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_PartyReturnStock", "PartyCode", TxtCustCode.Text, "ItemCode", Convert.ToString(GridInvoice[GridInvoice.Row, 1])));
                        double movedQty = 0.00;
                        if (StrAction == "Update")
                        {
                            movedQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_PurchaseReturnDt", "PurchaseReturnNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text, "PartCode", Convert.ToString(GridInvoice[GridInvoice.Row, 1])));
                        }
                        double Qty = Convert.ToDouble(GridInvoice[GridInvoice.Row, 4]);
                        if (Qty > (RejQty + movedQty))
                        {
                            MessageBox.Show("Quantity should not be greater than Stock Quantity", SW.strCompanyName);
                            GridInvoice[GridInvoice.Row, 4] = 0.00;
                        }
                    }
                }
                catch(Exception ex)
                {

                }
            }
        }

        private void txtremovaltime_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtRemovalTime.Text = Convert.ToString(SW.SWDateNow());
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpreparation_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtPreparation.Text == "")
                {
                    TxtPreparation.Text = Convert.ToString(SW.SWDateNow());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ConfigureCrystalReports1(string repPath, String strBillNo, String TitleName)
        {            
            SW.Readinifile();
            RptOut = new ReportDocument();
            string reportPath = String.Format("{0}\\" + repPath, Path.GetDirectoryName(Application.ExecutablePath));
            RptOut.Load(reportPath);            
            if (TitleName != "")
            {
                RptOut.DataDefinition.FormulaFields[0].Text = "'" + TitleName + "' ";
            }
            else
            {
                RptOut.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";
            }
            ConnectionInfo connectionInfo = new ConnectionInfo();
            connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
            connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
            connectionInfo.UserID = SW.ini_USERID.Trim();
            connectionInfo.Password = SW.ini_PASSWORD.Trim();
            SetDBLogonForReport(connectionInfo, RptOut);
            String strFormula;
            strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + strBillNo + "')";
            SetDBLogonForReport(connectionInfo, RptOut);
            RptOut.RecordSelectionFormula = strFormula;
            RptOut.PrintToPrinter(1, true, 0, 0);            
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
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
                if (TxtPreparation.Text == "")
                {
                    TxtPreparation.Text = Convert.ToString(SW.SWDateNow());
                }
                if (TxtRemovalTime.Text == "")
                {
                    TxtRemovalTime.Text = Convert.ToString(SW.SWDateNow());
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(GridInvoice))
                    {
                        CalTotal();
                        CalculateNetTotal();
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }         
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }       

        private void TxtSInvoice_Enter(object sender, EventArgs e)
        {
            if (TxtSInvoice.Text == "Press F1 For Choose")
            {
                TxtSInvoice.Text = "";
                TxtSInvoice.ForeColor = Color.Black;
            }     
        }

        private void TxtSInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_Leave(object sender, EventArgs e)
        {
            if (TxtSInvoice.Text.Length == 0)
            {
                TxtSInvoice.Text = "Press F1 For Choose";
                TxtSInvoice.ForeColor = Color.LightGray;
            } 
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                try
                {
                    SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                    dateTimePicker2.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    TxtSInvoice.Clear();
                    TxtSCustCode.Clear();
                    TxtSPartNo.Clear();
                    WaterMark();
                    FillGrid("FillGrid");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }       
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void frmInvoice_Activated(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {                   
                   
                    
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        private void TbCtrlInvoice_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                
                if (TbCtrlInvoice.SelectedTab.Text == "Edit")
                {
                    if (GrdType.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                      
                        TxtInvDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                      //  TxtInvDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        GridInvoice.Rows.Count = 2;
                        int currenrow = GridInvoice.Row;
                        if (GrdType.Rows.Count > 10)
                        {
                            BtnFirst.Visible = true;
                            BtnLast.Visible = true;
                            BtnPrevious.Visible = true;
                            BtnNext.Visible = true;
                        }
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }
                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                    }
                }
                else
                {
                    if (StrAction == "Cancel")
                    {                   
                        
                        GridInvoice.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GridInvoice.Rows.Count = 2;
                        TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtCustCode.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Purchase Return");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                 
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                
                    GridInvoice.Rows.Count = 1;
                    GridInvoice.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                  
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    this.GridInvoice.AllowEditing = true;
                    TxtCustCode.Enabled = true;
                    //CodeGen();
                    //FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GridInvoice.Cols[4].Editor = this.textBox11;
            GridInvoice.Cols[6].Editor = this.textBox3;
            GridInvoice.Cols[8].Editor = this.textBox1;
            GridInvoice.Cols[11].Editor = this.textBox2;
            GridInvoice.Cols[13].Editor = this.textBox14;
            GridInvoice.Cols[17].Editor = this.textBox16;
            GridInvoice.Cols[19].Editor = this.textBox4;
            GridInvoice.Cols[15].Editor = this.textBox5;
        }

        private void GridInvoice_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GridInvoice.RowSel >= 1)
                {
                    if (GridInvoice.MouseRow > 0)
                    {
                        if (GridInvoice.ColSel == 1)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_EnterCell(object sender, EventArgs e)
        {
           
        }

        private void GridInvoice_LeaveCell(object sender, EventArgs e)
        {
            try
            {
                if (GridInvoice.ColSel == 4)
                {
                    ChkInvQty();
                }
                if (GridInvoice.ColSel == 4 || GridInvoice.ColSel == 6 || GridInvoice.ColSel == 8 || GridInvoice.ColSel == 11 || GridInvoice.ColSel == 13 || GridInvoice.ColSel == 15 || GridInvoice.ColSel == 17 || GridInvoice.ColSel == 19)
                {
                    CalTotal();
                }
                if (GridInvoice.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                int j = GridInvoice.RowSel;
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_Click(object sender, EventArgs e)
        {
            try
            {
                //CalTotal();
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }      
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.Purchaseselect("", "FillGrid", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy"); 
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void Emp()
        {
            if (TxtSInvoice.Text == "Press F1 For Choose")
            {
                TxtSInvoice.Text = "";
            }
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
            }
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
        }

        private void FillGrid(string Event)
        {
            GrdType.Rows.Count = 1;
            if (Event == "FillGrid")
            {
                Ds = BL.Purchaseselect(TxtInvNo.Text, "FillGrid", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            }
            if (Event == "Get")
            {
                Ds = BL.Purchaseselect(TxtSInvoice.Text, "Get", TxtSPartNo.Text, "", TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrAccYear);
            }
            else if (Event == "FillGrid1")
            {
                Ds = BL.Purchaseselect(TxtSInvoice.Text, "FillGrid1", TxtSPartNo.Text, "", TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text,  CurrentPageIndex.ToString(), CmbPageSize.Text, MdlAuto.StrAccYear);
            }
            FillData(Ds, Event);
        }

        private void FillData(DataTable Ds, String Event)
        {
            try
            {
                GrdType.Rows.Count = 1;
                int row = Ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdType.Rows.Add();
                        if (Event == "FillGrid1")
                        {
                            GrdType[i + 1, 0] = Ds.Rows[i]["RowNumber"].ToString();
                        }
                        GrdType[i + 1, 1] = Ds.Rows[i]["PurchaseReturnNo"].ToString();
                        GrdType[i + 1, 2] = Convert.ToDateTime(Ds.Rows[i]["PurchaseReturnDate"]).ToString("dd/MM/yyyy");
                        GrdType[i + 1, 3] = Ds.Rows[i]["VendorCode"].ToString();
                        GrdType[i + 1, 4] = Ds.Rows[i]["PartyName"].ToString();
                        GrdType[i + 1, 5] = Ds.Rows[i]["partcode"].ToString();
                        GrdType[i + 1, 6] = Ds.Rows[i]["ItemName"].ToString();
                    }
                    GrdType.AutoSizeCols();
                }
                if (Event != "FillGrid1")
                {
                    SW.SWRowHeaderNocomp(GrdType);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void WaterMark()
        {
            if (TxtSInvoice.Text == "")
            {
                TxtSInvoice.ForeColor = Color.LightGray;
                TxtSInvoice.Text = "Press F1 For Choose";
                this.TxtSInvoice.Leave += new System.EventHandler(this.TxtSInvoice_Leave);
                this.TxtSInvoice.Enter += new System.EventHandler(this.TxtSInvoice_Enter);
            }
            if (TxtSPartNo.Text == "")
            {
                TxtSPartNo.ForeColor = Color.LightGray;
                TxtSPartNo.Text = "Press F1 For Choose";
                this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
                this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            }
            if (TxtSCustCode.Text == "")
            {
                TxtSCustCode.ForeColor = Color.LightGray;
                TxtSCustCode.Text = "Press F1 For Choose";
                this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
                this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);
            }
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.Handled = true;
            } 
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
            FrmV.ShowDialog(this);   
        }

        private void TxtSCustCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
                TxtSCustCode.ForeColor = Color.Black;
            }
        }

        private void TxtSCustCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSPartNo_Enter(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
                TxtSPartNo.ForeColor = Color.Black;
            }
        }

        private void TxtSPartNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text.Length == 0)
            {
                TxtSPartNo.Text = "Press F1 For Choose";
                TxtSPartNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.Handled = true;
            } 
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter3");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
            FrmV.ShowDialog(this);          
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            WaterMark();
        }

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int Selectedrow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (Convert.ToString(GrdType[Selectedrow, 1]) != "")
                    {
                        if (GrdType.ColSel == 7)
                        {
                            SW.SetFunctionalrights("Marketing", "Purchase Return");
                          //  frmInvoice_Activated("", e);
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                          
                            //string sp = (Convert.ToString(GrdType[Selectedrow, 1]));
                            //string[] sps;
                            //sps = sp.Split("/".ToCharArray());
                            //TxtInvNo.Text = Convert.ToString(GrdType[Selectedrow, 1]).Substring(sps[0].Length - 1, 7);
                            
                            DisplayHeaderTable(Convert.ToString(GrdType[Selectedrow, 1]));
                            DisplayDtTable(Convert.ToString(GrdType[Selectedrow, 1]));
                           
                          
                            TbCtrlInvoice.SelectedTab = Add;
          
                            SW.SWFormButtonStatus(this, "Update");
                            TxtCustCode.Enabled = false;
                        }
                        else if (GrdType.ColSel == 8)
                        {
                            SW.SetFunctionalrights("Marketing", "Purchase Return");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;
                            }

                            if (SW.ChkReverseData("Invoice No", "Tbl_GateOutwardDt", "TransNo", Convert.ToString(GrdType[Selectedrow, 1]), "Type", Invoice, "Gate OutWard") == false)
                            {
                                return;
                            }

                            string InvoiceNo = Convert.ToString(GrdType[Selectedrow, 1]);
                            string TblInvoiceNo = SW.SWGet_Name("PurchaseReturnNo", "Tbl_PurchaseReturnHd", "PurchaseReturnNo", InvoiceNo);
                            if (InvoiceNo == TblInvoiceNo)
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.Purchaseselect(Convert.ToString(GrdType[Selectedrow, 1]), "Delete", "", "", "", "", "", "", "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    TxtSInvoice.Clear();
                                    DtData1.Rows.Clear();
                                    DtData2.Rows.Clear();

                                    GridInvoice.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    Emp();
                                    FillGrid("FillGrid1");
                                    WaterMark();
                                    TxtboxClear();
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid("FillGrid1");
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                this.CurrentPageIndex = 1;
                                TxtPageNo.Text = CurrentPageIndex.ToString();
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                FillGrid("FillGrid1");
                                if (GrdType.Rows.Count > 1)
                                {
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                }
                                else
                                {
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = true;
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void check()
        {
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 4]) == "")
                {
                    GridInvoice[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 6]) == "")
                {
                    GridInvoice[i + 1, 6] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 8]) == "")
                {
                    GridInvoice[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 11]) == "")
                {
                    GridInvoice[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 13]) == "")
                {
                    GridInvoice[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 15]) == "")
                {
                    GridInvoice[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 17]) == "")
                {
                    GridInvoice[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 19]) == "")
                {
                    GridInvoice[i + 1, 19] = "0.00";
                }
            }
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox3, e);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    label41.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtLocationCode.ReadOnly = true;
                    label41.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Marketing Purchase Return");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox4, e);
        }

        private void textBox4_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox4);
        }

        private void textBox11_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox11, e);
        }

        private void textBox11_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox11);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox14_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox14, e);
        }

        private void textBox14_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox14);
        }

        private void textBox16_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox16, e);
        }

        private void textBox16_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox16);
        }

        private void txtTCSPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtTCSPer.Text), e);
            
        }

        private void txtTCSPer_TextChanged(object sender, EventArgs e)
        {
            Digit();
            CalculateNetTotal();
        }

        private void txtTCSPer_Validated(object sender, EventArgs e)
        {
            if (txtTCSPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(txtTCSPer.Text)))
                {
                    txtTCSPer.Text = "0.00";
                    txtTCSPer.Text = "0.00";
                    txtTCSPer.Focus();
                }
            }
        }

        private void GrdType_Click(object sender, EventArgs e)
        {

        }

    
        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox5, e);
        }

        private void textBox5_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox5);
        }

        private void TxtOtherCharges_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtOtherCharges.Text, e);
        }

        private void TxtOtherCharges_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }  
    }
}

