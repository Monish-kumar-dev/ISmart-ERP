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

namespace SWOT_MFG
{
    public partial class FrmSalesReturnGST : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo, Rowcount = 1;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow2 = null;
        DataTable DtData3 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataRow DRow3 = null;
        String LState = "", VState = "";
        double MissingQtyPer = 14.50;
        DataRow DRow4, DRow6, DRow7;
        DataTable DtRange = new DataTable();
        DataTable DtTax = new DataTable();
        DataTable DtDiscount = new DataTable();
        DataTable DtTaxAllocate = new DataTable();
        DataTable DtDisAllocate = new DataTable();
        double MissingQtyValueCal = 0.00;

        public FrmSalesReturnGST()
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_SalesReturnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtRetNo.Text = "SR" + Convert.ToString(string.Format("{0:D4}", IncNo));
                    TxtRetDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtRetDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtRetDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }


                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
            }
        }

        private void Digit()
        {
            if (TxtDiscount.Text == "") TxtDiscount.Text = "0.00";
            if (TxtTaxAmt.Text == "") TxtTaxAmt.Text = "0.00";
            if (TxtSpclDisAmt1.Text == "") TxtSpclDisAmt1.Text = "0.00";
            if (TxtGrand.Text == "") TxtGrand.Text = "0.00";
            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
            if (TxtRndAmt.Text == "") TxtRndAmt.Text = "0.00";
            if (TxtProductTotal.Text == "") TxtProductTotal.Text = "0.00";
            if (TxtGrand.Text == "") TxtGrand.Text = "0.00";
            if (TxtPackPer.Text == "") TxtPackPer.Text = "0.00";
            if (TxtDisAmt.Text == "") TxtDisAmt.Text = "0.00";
            if (TxtMissingSpare.Text == "") TxtMissingSpare.Text = "0.00";
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_SalesReturnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtRetNo.Text = "SR" + Convert.ToString(string.Format("{0:D4}", IncNo));

                }
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
             DRow = DtData1.NewRow();
             DataTable DtInsert = new DataTable();

             DtData1.Clear();
             DtData4.Rows.Clear();
             DtTaxAllocate.Rows.Clear();
             DtDiscount.Rows.Clear();
             DtDisAllocate.Rows.Clear();
             for (int i = 0; i < GridInvoice.RowCount - 1; i++)
             {
                 DRow = DtData1.NewRow();         
                DRow["SalesReturnNo"] = Convert.ToString(com);
                DRow["ProductCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[0].Value);
                DRow["Quantity"] = Convert.ToString(GridInvoice.Rows[i].Cells[2].Value);
                DRow["Uom"] = Convert.ToString(GridInvoice.Rows[i].Cells[3].Value);
                DRow["NOC"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[4].Value);
                DRow["PPC"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[5].Value);
                DRow["Rate"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[6].Value);
                DRow["Value"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[7].Value);
                DRow["AccRate"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[8].Value);
                DRow["AccValue"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[9].Value);
                DRow["EXTaxPer"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[10].Value);
                DRow["EXTaxCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[11].Value);
                DRow["EDPer"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[12].Value);
                DRow["EDAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[13].Value);
                DRow["AdditionalDuty"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[14].Value);
                DRow["CessPer"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[15].Value);
                DRow["CessAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[16].Value);
                DRow["SHPer"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[17].Value);
                DRow["SHAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[18].Value);
                DRow["SchemeQty"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[19].Value);
                DRow["SchemeAmt"] = Convert.ToString(GridInvoice.Rows[i].Cells[20].Value);
                DRow["SpClDisPer1"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[21].Value);
                DRow["SpClDisAmt1"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[22].Value);
                DRow["SpClDisPer2"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[23].Value);
                DRow["SpClDisAmt2"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[24].Value);
                DRow["CashDiscountPer"] = Convert.ToString(GridInvoice.Rows[i].Cells[25].Value);
                DRow["CashDiscount"] = Convert.ToString(GridInvoice.Rows[i].Cells[26].Value);
                DRow["NetTaxableValue"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[27].Value);
                DRow["RateOfTax"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[28].Value);
                DRow["TaxCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[29].Value);
                DRow["TaxAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[30].Value);              
                DRow["Total"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[31].Value);

                DRow["GST"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[32].Value);

                DRow["CGST"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[33].Value);

                DRow["CGstAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[34].Value);

                DRow["SGST"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[35].Value);

                DRow["SGstAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[36].Value);

                DRow["IGST"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[37].Value);

                DRow["IGstAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[38].Value);

                DRow["UGST"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[39].Value);

                DRow["UGstAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[40].Value);

                DRow["NetAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[41].Value);


                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow);
                DtAllocate = DtData1;
            }

            for (int i = 0; i < GrdInvoiceTaxDetails.RowCount - 1; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["SalesReturnNo"] = Convert.ToString(com);
                DRow4["TaxCode"] = Convert.ToString(GrdInvoiceTaxDetails.Rows[i].Cells[0].Value);
                DRow4["ItemCategory"] = Convert.ToString(GrdInvoiceTaxDetails.Rows[i].Cells[1].Value);
                DRow4["TaxDiscription"] = Convert.ToString(GrdInvoiceTaxDetails.Rows[i].Cells[2].Value);
                DRow4["TaxAmount"] = Convert.ToDouble(GrdInvoiceTaxDetails.Rows[i].Cells[3].Value);
                DRow4["Amount"] = Convert.ToDouble(GrdInvoiceTaxDetails.Rows[i].Cells[4].Value);
                DRow4["SlNo"] = Convert.ToInt32(i + 1);
                DtData4.Rows.Add(DRow4);
                DtTaxAllocate = DtData4;
            }


            for (int i = 0; i < GridDiscountDetails.RowCount - 1; i++)
            {
                DRow6 = DtDiscount.NewRow();
                DRow6["SalesReturnNo"] = Convert.ToString(com);
                DRow6["DisCode"] = Convert.ToString(GridDiscountDetails.Rows[i].Cells[0].Value);
                DRow6["DisName"] = Convert.ToString(GridDiscountDetails.Rows[i].Cells[1].Value);
                DRow6["DisPer"] = Convert.ToDouble(GridDiscountDetails.Rows[i].Cells[2].Value);
                DRow6["DisAmount"] = Convert.ToDouble(GridDiscountDetails.Rows[i].Cells[3].Value);
                DRow6["SlNo"] = Convert.ToInt32(i + 1);
                DtDiscount.Rows.Add(DRow6);
                DtDisAllocate = DtDiscount;
            }

            DataTable dtaccount = new DataTable();

            dtaccount.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("ByTo", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("AccCode", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("AccName", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("Debit", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("Credit", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("SlNo", typeof(string)));


            for (int i = 0; i < GrdAccount.Rows.Count - 1; i++)
            {
                DRow7 = dtaccount.NewRow();
                DRow7["SalesReturnNo"] = Convert.ToString(com);
                DRow7["ByTo"] = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value);
                DRow7["AccCode"] = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                DRow7["AccName"] = Convert.ToString(GrdAccount.Rows[i].Cells[2].Value);
                DRow7["Debit"] = Convert.ToString(GrdAccount.Rows[i].Cells[3].Value);
                DRow7["Credit"] = Convert.ToString(GrdAccount.Rows[i].Cells[4].Value);
                DRow7["SlNo"] = (i + 1).ToString();
                dtaccount.Rows.Add(DRow7);
            }
             double MissingQtyValueCal = 0.00;
             //if (PopUp.MissingItem != null)
             //{
             //    if (PopUp.MissingItem.Rows.Count > 0)
             //    {
             //        object MissingQtyValue = PopUp.MissingItem.Compute("Sum(Amount)", "Select='1'");
             //        if (Convert.ToString(MissingQtyValue) != "")
             //        {
             //            MissingQtyValueCal = Convert.ToDouble(MissingQtyValue);
             //        }
             //        else
             //        {
             //            MissingQtyValueCal = 0.00;
             //        }
             //        MissingQtyValueCal = (MissingQtyValueCal * MissingQtyPer) / 100;
             //    }
             //}
            DtAllocate2 = DtData2;
            DtAllocate3 = DtData3;
            DtInsert = BL.SalesReturn(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text,TxtRetDate.Text,TxtRetNo.Text.Substring(2, 4),
            TxtAccYear.Text,SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TxtLocationCode.Text,
            TxtLocationName.Text, TxtInvoiceNo.Text, TxtInvoiceDate.Text, TxtFrom.Text, TxtToCode.Text, DtAllocate, DtAllocate2, DtAllocate3, 
            txtTotalQty.Text, txtTotalAmount.Text, txtCustomerCode.Text,txtNarration.Text,DtDisAllocate,DtTaxAllocate,TxtProductTotal.Text,TxtDisAmt.Text,
            TxtSpclDisAmt1.Text, txtSplDiscount2.Text, txtCashDiscount.Text, TxtSubTot.Text, TxtTaxAmt.Text, TxtNetTot.Text, txtRoundOff.Text, cboRoundOff.Text, dtaccount, TxtGrn.Text,TxtMissingSpare.Text,
            PopUp.MissingItem, MissingQtyPer, MissingQtyValueCal.ToString(), TxtRndAmt.Text);

            DataTable Deletedt = BL.SalesRetSelect("Del1",com.ToString(),TxtLocationCode.Text,"");

            int j = 0;
            string CreditAccount = "0";
            string DebitAccount = "0";
            string DebitAccountName = "";
            string CreditAccountName = "";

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
                        if (GrdAccount.Rows[j].Cells[0].Value.ToString() == "BY")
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
                        if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "TO")
                        {
                            DebitAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                            DebitAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                        }
                    }
                }



                string AccountCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                Double DrEntry = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                String salHead = "", Narration;
                if (i == 0)
                {
                    salHead = AccountCode;
                }
                Narration = txtNarration.Text;
                DataTable dtTrans = new DataTable();

                if (ByTo == "BY")
                {
                    dtTrans = BL.GACTransaction(com.ToString(), TxtRetDate.Text, "", AccCode,Credit, DebitAccountName, "", Narration, "SR", "BY", TxtAccYear.Text, "", TxtRetDate.Text, "0", DebitAccount, "", "", "Insert", "");

                }
                if (ByTo == "TO")
                {
                    dtTrans = BL.GACTransaction(com.ToString(), TxtRetDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "SR", "BY", TxtAccYear.Text, "", TxtRetDate.Text, "0", CreditAccount, "", "", "Insert", "");

                }
            }

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdSalRet.Rows.Clear();
                GridInvoice.Rows.Clear();
                GridDiscountDetails.Rows.Clear();
                GrdInvoiceTaxDetails.Rows.Clear();
                GrdAccount.Rows.Clear();
                SW.SWCntrlsClear(this);

                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                DtData1.Clear();
                DtData2.Clear();
                DtData3.Clear();
                DtDiscount.Clear();
                DtTax.Clear();
                DtData.Clear();
                SW.SetFunctionalrights("Marketing", "Sales Return");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtRetDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"); 
                BtnMissingQty.Enabled = false;
                TxtLocationCode.Focus();
                Rowcount = 1;
                if (PopUp.MissingItem != null)
                {
                    PopUp.MissingItem.Rows.Clear();
                }
                MissingQtyValueCal = 0.0;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SalesReturn":
                        SW.SWComSearch("select distinct SalesReturnNo,SalesReturnDate,LocationCode from Tbl_SalesReturnHd where  Accyear='" + Convert.ToString(SWOT_MFG.MdlAuto.StrAccYear) + "' ", "Sales Return", "SalesReturnNo", "SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "desc", "LocationCode", "Location Code", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ToLocation":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "ToLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                      //  SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                       // SW.SWComSearch("select distinct  a.CustomerCode,a.CustomerName,a.Branch from Tbl_CustomerHt a ", "Customer", "a.CustomerCode", "a.CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "a.Branch", "Branch", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName,b.Branch  from Tbl_Invoicehd a,ViwAllVendors b where a.CustomerCode=b.CustomerCode", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "b.Branch", "Branch", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "selectDetails":
                        SW.SWComSearch("select distinct a.InvoiceNo,a.InvoiceDate,a.CustomerCode,b.CustomerName from  ViwSaleRetPnd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and  right(InvoiceNo,9)='" + MdlAuto.StrAccYear + "' and LocationCode='" + TxtLocationCode.Text + "' ", "selectDetails", "a.InvoiceNo", "a.InvoiceDate", this, "Where", "Invoice No", "Invoice Date", "Desc", "a.CustomerCode", "Customer Code", "b.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "BatchLocation":
                        SW.SWComSearch("select distinct MfgPreFix,MfgCode,MfgName from Tbl_MFGLocation where MfgType='Vendor'", "BatchLocation", "MfgPreFix", "MfgCode", this, "where", "MFG Location", "Vendor Code", "ASC", "MfgName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        SW.SWComSearch("select distinct a.PartCode,b.ItemName,b.UOM,a.Qty,a.Rate,a.GstPer  from Tbl_InvoiceDt1 a inner join Tbl_ItemHd b on a.PartCode=b.ItemCode left join viwSlaesReturnInvoice c on a.PartCode=c.ItemCode  where a.InvoiceNo='" + TxtInvoiceNo.Text + "'", "Item", "a.PartCode", "b.ItemName", this, "", "Item Code", "Item Name", "Desc", "b.Uom", "Uom", "a.Qty", "Qty", "a.Rate", "Rate", "a.GstPer", "GstPer", "", "", "", 0, "");
                        break;

                    case "Tax":
                        //SW.SWComSearch("select distinct percentage,TaxCode,SPercentage1,SPercentage2,SPercentage3 from Tbl_TaxMaster where LEFT(TaxCode,1)='S'", "Tax", "percentage", "TaxCode", this, "where", "Percentage", "Tax Code", "Desc", "SPercentage1", "SPercentage1", "SPercentage2", "SPercentage2", "SPercentage3", "SPercentage3", "", "", "", "", "", 0, "");
                        //if (CboInvType.Text == "Purchase Return" || CmbAsSuchSale.Text == "Yes")
                        //{
                        //    SW.SWComSearch("select  TaxGroupName,TaxCode,percentage,Description  from Tbl_TaxMaster  where Purchase=1 and TaxGroupCode = 'T0002'", "Tax", "TaxGroupName", "TaxCode", this, "where", "Tax Group", "Tax Code", "Desc", "Percentage", "Tax Percentage", "Description", "Tax Description", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else
                        {
                            SW.SWComSearch("select  TaxGroupName,TaxCode,percentage,Description  from Tbl_TaxMaster  where sales=1", "Tax", "TaxGroupName", "TaxCode", this, "where", "Tax Group", "Tax Code", "Desc", "Percentage", "Tax Percentage", "Description", "Tax Description", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "RatTax":
                        //SW.SWComSearch("select distinct SPercentage1,TaxCode,percentage,TaxGroupName from Tbl_TaxMaster", "RatTax", "SPercentage1", "TaxCode", this, "", "SPercentage1", "Tax Code", "Desc", "percentage", "percentage", "TaxGroupName", "TaxGroupName", "", "", "", "", "", "", "", 0, "");
                        //if (CboInvType.Text == "Purchase Return")
                        //{
                        //    SW.SWComSearch("select  TaxGroupName,AccCode1,Spercentage1,Description  from Tbl_TaxMaster  where Purchase=1  and TaxGroupCode = 'T0001'", "RatTax", "TaxGroupName", "AccCode1", this, "where", "Tax Group", "Tax Code", "Desc", "SPercentage1", "Tax Percentage", "Description", "Tax Description", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else
                        {
                            SW.SWComSearch("select  TaxGroupName,AccCode1,Spercentage1,Description  from Tbl_TaxMaster  where sales=1  and TaxGroupCode = 'T0001'", "RatTax", "TaxGroupName", "AccCode1", this, "where", "Tax Group", "Tax Code", "Desc", "SPercentage1", "Tax Percentage", "Description", "Tax Description", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Discount":
                        SW.SWComSearch("select DiscountCode,DiscountName,Percentage  from Tbl_DiscountMaster ", "Discount", "DiscountCode", "DiscountName", this, "", "Discount Code", "Discount Name", "Desc", "Percentage", "Percentage", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "InvoiceNo":
                        SW.SWComSearch("select distinct a.InvoiceNo,a.InvoiceDate from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and a.CustomerCode='" + txtCustomerCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "'", "InvoiceNo", "a.InvoiceNo", "a.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CustomerCode":
                        SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and a.LocationCode='" + TxtLocationCode.Text + "'", "CustomerCode", "a.CustomerCode", "a.CustomerName", this, "Where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                //  int row = 0;
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Sales Return":
                        TxtSRetNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        txtCustomerCode.Clear();
                        txtCustomerName.Clear();
                        TxtInvoiceDate.Clear();
                        TxtInvoiceNo.Clear();
                        GrdSalRet.Rows.Clear();
                        GrdSalRet.Rows.Clear();
                        txtCustomerCode.Focus();
                        LState=SW.SWGet_Name("StateName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                        if (txtCustomerCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", txtCustomerCode.Text);
                        }
                        break;

                    case "CustomerCode":
                        txtCustomerCode.Text = FrmView.listvar;
                        txtCustomerName.Text = FrmView.ListSubVar;
                        TxtInvoiceNo.Clear();
                        TxtInvoiceDate.Clear();
                        GrdSalRet.Rows.Clear();
                           if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                           if (txtCustomerCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", txtCustomerCode.Text);
                        }
                        break;

                    case "InvoiceNo":
                        TxtInvoiceNo.Text = FrmView.listvar;
                        TxtInvoiceDate.Text =Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        GrdSalRet.Rows.Clear();
                        break;


                    case "BatchLocation":
                        int RowCount = GrdInwardSlMain.RowCount;
                        if ((GrdInwardSlMain.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdInwardSlMain.RowCount;
                            GrdInwardSlMain.Rows.Add();
                            GrdInwardSlMain.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdInwardSlMain.Rows[RowCount - 1].Cells[1].Selected = true;
                            GrdInwardSlMain.CurrentCell = GrdInwardSlMain.Rows[RowCount - 1].Cells[1];
                        }
                        else
                        {
                            GrdInwardSlMain.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdInwardSlMain.CurrentRow.Cells[1].Selected = true;
                            GrdInwardSlMain.CurrentCell = GrdInwardSlMain.CurrentRow.Cells[1];
                        }
                        break;

                    case "Discount":
                        RowCount = GridDiscountDetails.RowCount;
                        if ((GridDiscountDetails.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridDiscountDetails, FrmView.listvar, 0))
                            {
                                RowCount = GridDiscountDetails.RowCount;
                                GridDiscountDetails.Rows.Add();
                                GridDiscountDetails.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridDiscountDetails.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GridDiscountDetails.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                string DiscountType = SW.SWGet_Name("DiscountType", "Tbl_DiscountMaster", "DiscountCode", FrmView.listvar);
                                DiscountValues(DiscountType, FrmView.listvar, Convert.ToDouble(FrmView.ListSubVar1));
                                SubTotal();
                                TaxTotal();
                                DisCountAmountDetails();



                            }
                            else
                            {
                                MessageBox.Show("This Discount Already Exist", SW.strCompanyName);
                                return;

                            }

                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridDiscountDetails, FrmView.listvar, 0))
                            {
                                GridDiscountDetails.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridDiscountDetails.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GridDiscountDetails.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                string DiscountType = SW.SWGet_Name("DiscountType", "Tbl_DiscountMaster", "DiscountCode", FrmView.listvar);
                                DiscountValues(DiscountType, FrmView.listvar, Convert.ToDouble(FrmView.ListSubVar1));
                                SubTotal();

                                TaxTotal();
                                DisCountAmountDetails();


                            }
                            else
                            {
                                MessageBox.Show("This Discount Already Exist", SW.strCompanyName);
                                return;

                            }
                        }
                        break;




                    case "Tax":
                        RowCount = GridInvoice.RowCount;
                        DataTable DTTax1 = new DataTable();
                        if ((GridInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridInvoice.RowCount;
                            GridInvoice.Rows.Add();

                            DTTax1 = BL.Invoiceselect(FrmView.ListSubVar, "Tax", "","","","","","");
                            if (DTTax1.Rows.Count > 0)
                            {

                                GridInvoice.Rows[RowCount - 1].Cells[10].Value = DTTax1.Rows[0]["percentage"].ToString();
                                GridInvoice.Rows[RowCount - 1].Cells[11].Value = DTTax1.Rows[0]["TaxCode"].ToString();
                                GridInvoice.Rows[RowCount - 1].Cells[12].Value = DTTax1.Rows[0]["SPercentage1"].ToString();
                                GridInvoice.Rows[RowCount - 1].Cells[15].Value = DTTax1.Rows[0]["SPercentage2"].ToString();
                                GridInvoice.Rows[RowCount - 1].Cells[17].Value = DTTax1.Rows[0]["SPercentage3"].ToString();
                                GridInvoice.Rows[RowCount - 1].Cells[19].Selected = true;
                                GridInvoice.CurrentCell = GridInvoice.Rows[RowCount - 1].Cells[19];

                            }


                        }
                        else
                        {

                            DTTax1 = BL.Invoiceselect(FrmView.ListSubVar, "Tax", "","","","","","");
                            if (DTTax1.Rows.Count > 0)
                            {
                                GridInvoice.CurrentRow.Cells[10].Value = DTTax1.Rows[0]["percentage"].ToString();
                                GridInvoice.CurrentRow.Cells[11].Value = DTTax1.Rows[0]["TaxCode"].ToString();
                                GridInvoice.CurrentRow.Cells[12].Value = DTTax1.Rows[0]["SPercentage1"].ToString();
                                GridInvoice.CurrentRow.Cells[15].Value = DTTax1.Rows[0]["SPercentage2"].ToString();
                                GridInvoice.CurrentRow.Cells[17].Value = DTTax1.Rows[0]["SPercentage3"].ToString();
                                GridInvoice.CurrentRow.Cells[19].Selected = true;
                                GridInvoice.CurrentCell = GridInvoice.CurrentRow.Cells[19];
                            }
                        }
                        TaxTotal();


                        break;


                    case "RatTax":
                        RowCount = GridInvoice.RowCount;
                        if ((GridInvoice.CurrentCell.RowIndex) == RowCount)
                        {
                            RowCount = GridInvoice.RowCount;
                            GridInvoice.Rows.Add();
                            GridInvoice.Rows[RowCount - 1].Cells[28].Value = FrmView.ListSubVar1;
                            GridInvoice.Rows[RowCount - 1].Cells[29].Value = FrmView.ListSubVar;
                            GridInvoice.Rows[RowCount - 1].Cells[30].Selected = true;
                            GridInvoice.CurrentCell = GridInvoice.Rows[RowCount - 1].Cells[30];

                        }
                        else
                        {

                            GridInvoice.CurrentRow.Cells[28].Value = FrmView.ListSubVar1;
                            GridInvoice.CurrentRow.Cells[29].Value = FrmView.ListSubVar;
                            GridInvoice.CurrentRow.Cells[30].Selected = true;
                            GridInvoice.CurrentCell = GridInvoice.CurrentRow.Cells[30];

                        }
                        SubTotal();
                        TaxTotal();
                        break;

                    case "Item":
                         RowCount = GridInvoice.RowCount;
                        if ((GridInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridInvoice, FrmView.listvar, 0))
                            {
                                RowCount = GridInvoice.RowCount;
                                GridInvoice.Rows.Add();
                                GridInvoice.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridInvoice.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GridInvoice.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GridInvoice.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar2;
                                GridInvoice.Rows[RowCount - 1].Cells[2].Selected = true;
                                GridInvoice.Rows[Rowcount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                GridInvoice.Rows[Rowcount - 1].Cells[32].Value = FrmView.ListSubVar4;
                                GridInvoice.CurrentCell = GridInvoice.Rows[RowCount - 1].Cells[2];
                                PndQty();
                            }
                            else
                            {
                                MessageBox.Show("Prodcut Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridInvoice, FrmView.listvar, 0))
                            {
                                GridInvoice.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridInvoice.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GridInvoice.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                GridInvoice.CurrentRow.Cells[2].Value = FrmView.ListSubVar2;
                                GridInvoice.CurrentRow.Cells[2].Selected = true;
                                GridInvoice.CurrentCell = GridInvoice.CurrentRow.Cells[2];
                                PndQty();
                            }
                            else
                            {
                                MessageBox.Show("Product Code Already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                        }

                        break;

                    case "selectDetails":
                        TxtInvoiceNo.Text = FrmView.listvar;
                        TxtInvoiceDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        txtCustomerCode.Text = FrmView.ListSubVar1;
                        txtCustomerName.Text = FrmView.ListSubVar2;
                        TxtFrom.Text = SW.SWGet_Name("LocationCode", "Tbl_SalesReturnHd", "SalesReturnNo", FrmView.listvar);
                        TxtFromName.Text = SW.SWGet_Name("LocationName", "Tbl_SalesReturnHd", "SalesReturnNo", FrmView.listvar);

                        GrdSalRet.Rows.Clear();
                        DataTable Dt = new DataTable();
                        Dt = BL.SalesRetSelect("SelectDetails", TxtInvoiceNo.Text, TxtLocationCode.Text, "");
                        if (Dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < Dt.Rows.Count; i++)
                            {
                                GrdSalRet.Rows.Add();
                                GrdSalRet.Rows[i].Cells[0].Value = Dt.Rows[i]["ProductCode"].ToString();
                                GrdSalRet.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSalRet.Rows[i].Cells[0].Value));
                                GrdSalRet.Rows[i].Cells[2].Value = Dt.Rows[i]["PndQty"].ToString();
                                GrdSalRet.Rows[i].Cells[3].Value = Dt.Rows[i]["PndQty"].ToString();
                                GrdSalRet.Rows[i].Cells[4].Value = Dt.Rows[i]["Uom"].ToString();
                                //GrdSalRet.Rows[i].Cells[5].Value = Dt.Rows[i]["PPC"].ToString();
                                //GrdSalRet.Rows[i].Cells[6].Value = Dt.Rows[i]["NOC"].ToString();
                                GrdSalRet.Rows[i].Cells[7].Value = Dt.Rows[i]["Rate"].ToString();
                                //  GrdSalRet.Rows[i].Cells[8].Value = Dt.Rows[i]["Value"].ToString();
                            }
                            TotalAmount();
                        }
                        GrdSalRet.Focus();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void DiscountValues(string DiscountType, string DisCode, double DisPer)
        {


            int SplCount = 0;

            if (DiscountType == "Cash" || DiscountType == "Special")
            {

                if (DiscountType == "Special")
                {
                    for (int j = 0; j < GridDiscountDetails.RowCount - 1; j++)
                    {
                        string DisCode1 = Convert.ToString(GridDiscountDetails.Rows[j].Cells[0].Value);
                        if (SW.SWGet_Name("DiscountType", "Tbl_DiscountMaster", "DiscountCode", DisCode1) == "Special")
                        {
                            SplCount = SplCount + 1;
                        }
                    }
                }


                if (DiscountType == "Cash")
                {
                    for (int i = 0; i < GridInvoice.RowCount - 1; i++)
                    {
                        GridInvoice.Rows[i].Cells[25].Value = DisPer.ToString();
                    }

                }
                else if (DiscountType == "Special" && SplCount == 1)
                {
                    for (int i = 0; i < GridInvoice.RowCount - 1; i++)
                    {
                        GridInvoice.Rows[i].Cells[21].Value = DisPer.ToString();
                    }



                }
                else if (DiscountType == "Special" && SplCount == 2)
                {
                    for (int i = 0; i < GridInvoice.RowCount - 1; i++)
                    {
                        GridInvoice.Rows[i].Cells[23].Value = DisPer.ToString();
                    }




                }
            }
        }

        public void DisplayHeaderTable(String InwardNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.SalesRetSelect("SelectHd", InwardNo, "", "");
                if (DS.Rows.Count > 0)
                {
                    string[] no = InwardNo.Split('/');
                    TxtRetNo.Text = no[0].Substring(no[0].Length - 6, 6);
                    if (Convert.ToString(DS.Rows[0]["SalesReturnDate"]) == "")
                    {
                        TxtRetDate.Text = "";
                    }
                    else
                    {
                        TxtRetDate.Text = Convert.ToDateTime(DS.Rows[0]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtAccYear.Text = DS.Rows[0]["AccYear"].ToString();

                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = DS.Rows[0]["LocationName"].ToString();
                    TxtFrom.Text = DS.Rows[0]["FrmLocationCode"].ToString();
                    TxtFromName.Text = "";
                    TxtToCode.Text = DS.Rows[0]["ToLocationCode"].ToString();
                    TxtToName.Text = "";
                    TxtInvoiceNo.Text = DS.Rows[0]["InvoiceNo"].ToString();
                    TxtAccY.Text = DS.Rows[0]["AccYear"].ToString();
                    txtTotalQty.Text = DS.Rows[0]["TotalQty"].ToString();
                    txtTotalAmount.Text = DS.Rows[0]["TotalAmount"].ToString();
                    txtCustomerCode.Text = DS.Rows[0]["CustomerCode"].ToString();
                    txtCustomerName.Text = SW.SWGetTblFld("CustomerName", "ViwAllVendors", "CustomerCode", DS.Rows[0]["CustomerCode"].ToString(), "", "", "", "");
                    if (Convert.ToString(DS.Rows[0]["InvoiceDate"]) == "")
                    {
                        TxtInvoiceDate.Text = "";
                    }
                    else
                    {
                        TxtInvoiceDate.Text = Convert.ToDateTime(DS.Rows[0]["InvoiceDate"]).ToString("dd/MM/yyyy");
                    }
                    txtNarration.Text = DS.Rows[0]["Narration"].ToString();
                    TxtProductTotal.Text = DS.Rows[0]["ProductTotal"].ToString();
                    TxtDisAmt.Text = DS.Rows[0]["ShemeDiscount"].ToString();
                    TxtSpclDisAmt1.Text = DS.Rows[0]["SPCLDis1"].ToString();
                    txtSplDiscount2.Text = DS.Rows[0]["SPCLDis2"].ToString();
                    txtCashDiscount.Text = DS.Rows[0]["CashDiscount"].ToString();
                    TxtSubTot.Text = DS.Rows[0]["SubTotal"].ToString();
                    TxtTaxAmt.Text = DS.Rows[0]["VatAmount"].ToString();
                    TxtNetTot.Text = DS.Rows[0]["NetAmount"].ToString();
                    txtRoundOff.Text = DS.Rows[0]["RoundoffValue"].ToString();
                    cboRoundOff.Text = DS.Rows[0]["RoundoffType"].ToString();
                    TxtGrn.Text = DS.Rows[0]["GRNNo"].ToString();

                    if (Convert.ToString(DS.Rows[0]["GRNNO"]) != "")
                    {
                        Rowcount = 0;
                    }
                    TxtMissingSpare.Text = DS.Rows[0]["MissSpareValue"].ToString();
                    PopUp Pop = new PopUp();
                    PopUp.MissingItem = BL.SalesRetSelect("Selectshortage", TxtGrn.Text, TxtRetDate.Text, "");
                    if (PopUp.MissingItem.Rows.Count > 0)
                    {
                        BtnMissingQty.Enabled = true;
                    }
                    else
                    {
                        BtnMissingQty.Enabled = false;
                    }
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (txtCustomerCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", txtCustomerCode.Text);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String InwardNo)
        {
            try
            {
                GridInvoice.Rows.Clear();
                DataTable DS = new DataTable();
                DS = BL.SalesRetSelect("SelectDt", InwardNo, "", "");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GridInvoice.Rows.Add();
                        GridInvoice.Rows[i].Cells[0].Value = DS.Rows[i]["ItemCode"].ToString();
                        GridInvoice.Rows[i].Cells[1].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GridInvoice.Rows[i].Cells[2].Value = DS.Rows[i]["ReceivedQty"].ToString();
                        GridInvoice.Rows[i].Cells[3].Value = DS.Rows[i]["Uom"].ToString();

                        GridInvoice.Rows[i].Cells[4].Value = DS.Rows[i]["PPC"].ToString();
                        GridInvoice.Rows[i].Cells[5].Value = DS.Rows[i]["NOC"].ToString();

                        GridInvoice.Rows[i].Cells[6].Value = DS.Rows[i]["Rate"].ToString();
                        GridInvoice.Rows[i].Cells[7].Value = DS.Rows[i]["Amount"].ToString();
                        GridInvoice.Rows[i].Cells[8].Value = DS.Rows[i]["AccRate"].ToString();
                        GridInvoice.Rows[i].Cells[9].Value = DS.Rows[i]["AccValue"].ToString();
                        GridInvoice.Rows[i].Cells[10].Value = DS.Rows[i]["EXTaxPer"].ToString();
                        GridInvoice.Rows[i].Cells[11].Value = DS.Rows[i]["EXTaxCode"].ToString();
                        GridInvoice.Rows[i].Cells[12].Value = DS.Rows[i]["EDPer"].ToString();
                        GridInvoice.Rows[i].Cells[13].Value = DS.Rows[i]["EDAmount"].ToString();
                        GridInvoice.Rows[i].Cells[14].Value = DS.Rows[i]["AdditionalDuty"].ToString();
                        GridInvoice.Rows[i].Cells[15].Value = DS.Rows[i]["CessPer"].ToString();
                        GridInvoice.Rows[i].Cells[16].Value = DS.Rows[i]["CessAmount"].ToString();
                        GridInvoice.Rows[i].Cells[17].Value = DS.Rows[i]["SHPer"].ToString();
                        GridInvoice.Rows[i].Cells[18].Value = DS.Rows[i]["SHAmount"].ToString();
                        GridInvoice.Rows[i].Cells[19].Value = DS.Rows[i]["SchemeQty"].ToString();
                        GridInvoice.Rows[i].Cells[20].Value = DS.Rows[i]["SchemeAmt"].ToString();
                        GridInvoice.Rows[i].Cells[21].Value = DS.Rows[i]["SpClDisPer1"].ToString();
                        GridInvoice.Rows[i].Cells[22].Value = DS.Rows[i]["SpClDisAmt1"].ToString();
                        GridInvoice.Rows[i].Cells[23].Value = DS.Rows[i]["SpClDisPer2"].ToString();
                        GridInvoice.Rows[i].Cells[24].Value = DS.Rows[i]["SpClDisAmt2"].ToString();
                        GridInvoice.Rows[i].Cells[25].Value = DS.Rows[i]["CashDiscountPer"].ToString();
                        GridInvoice.Rows[i].Cells[26].Value = DS.Rows[i]["CashDiscount"].ToString();
                        GridInvoice.Rows[i].Cells[27].Value = DS.Rows[i]["NetTaxableValue"].ToString();
                        GridInvoice.Rows[i].Cells[28].Value = DS.Rows[i]["RateOfTax"].ToString();
                        GridInvoice.Rows[i].Cells[29].Value = DS.Rows[i]["TaxCode"].ToString();
                        GridInvoice.Rows[i].Cells[30].Value = DS.Rows[i]["TaxAmount"].ToString();
                        GridInvoice.Rows[i].Cells[31].Value = DS.Rows[i]["TotalAmount"].ToString();

                        GridInvoice.Rows[i].Cells[32].Value = DS.Rows[i]["GST"].ToString();
                        GridInvoice.Rows[i].Cells[33].Value = DS.Rows[i]["CGST"].ToString();
                        GridInvoice.Rows[i].Cells[34].Value = DS.Rows[i]["CGstAmount"].ToString();
                        GridInvoice.Rows[i].Cells[35].Value = DS.Rows[i]["SGST"].ToString();
                        GridInvoice.Rows[i].Cells[36].Value = DS.Rows[i]["SGstAmount"].ToString();
                        GridInvoice.Rows[i].Cells[37].Value = DS.Rows[i]["IGST"].ToString();
                        GridInvoice.Rows[i].Cells[38].Value = DS.Rows[i]["IGstAmount"].ToString();

                        GridInvoice.Rows[i].Cells[39].Value = DS.Rows[i]["UGST"].ToString();
                        GridInvoice.Rows[i].Cells[40].Value = DS.Rows[i]["UGstAmount"].ToString();
                        GridInvoice.Rows[i].Cells[41].Value = DS.Rows[i]["NetAmount"].ToString();

                    }
                    SubTotal();
                    TotalAmount();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPacking(String Type, string InwardNo)
        {
            try
            {
                DtData1 = BL.SalesRetSelect("SelectInner", InwardNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySerialNo(String Type, string InwardNo)
        {
            try
            {
                DtData2 = BL.SalesRetSelect("SelectInner2", InwardNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySerialNoMain(String Type, string InwardNo)
        {
            try
            {
                DtData3 = BL.SalesRetSelect("SerialNoMain", InwardNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalesReturn_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Sales Return");
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }

                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWGridColor(GridInvoice);
                SW.SWRowHeaderNo(GridInvoice);
                SW.SWGridColor(GrdInwardSlMain);
                SW.SWRowHeaderNo(GrdInwardSlMain);

                SW.SWGridColor(GridDiscountDetails);
                SW.SWRowHeaderNo(GridDiscountDetails);

                SW.SWGridColor(GrdInvoiceTaxDetails);
                SW.SWRowHeaderNo(GrdInvoiceTaxDetails);

                SW.SWGridColor(GrdAccount);
                SW.SWRowHeaderNo(GrdAccount);


                DTP1.Value =  Convert.ToDateTime(SW.SWDateNow());
                StrAction = "Save";
                
                SW.SWFormButtonStatus(this, "");
                TxtRetNo.ReadOnly = true;
                TxtLocationCode.Focus();
                BtnMissingQty.Enabled = false;

                DtData1.Columns.Add(new DataColumn("SalesReturnNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ProductCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("RateOfTax", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TaxCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Quantity", typeof(String)));
                DtData1.Columns.Add(new DataColumn("NOC", typeof(String)));
                DtData1.Columns.Add(new DataColumn("PPC", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Rate", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Value", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AccRate", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AccValue", typeof(String)));
                DtData1.Columns.Add(new DataColumn("EXTaxPer", typeof(String)));
                DtData1.Columns.Add(new DataColumn("EXTaxCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("EDPer", typeof(String)));
                DtData1.Columns.Add(new DataColumn("EDAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AdditionalDuty", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CessPer", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CessAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SHPer", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SHAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SchemeQty", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SchemeAmt", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CashDiscountPer", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SpClDisPer1", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SpClDisAmt1", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SpClDisPer2", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SpClDisAmt2", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CashDiscount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("NetTaxableValue", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TaxAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Total", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtData1.Columns.Add(new DataColumn("GST", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CGST", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CGstAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SGST", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SGstAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("IGST", typeof(String)));
                DtData1.Columns.Add(new DataColumn("IGstAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("UGST", typeof(String)));
                DtData1.Columns.Add(new DataColumn("UGstAmount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("NetAmount", typeof(String)));


                //DtData.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                //DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                //DtData.Columns.Add(new DataColumn("PndQty", typeof(double)));
                //DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
                //DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
                //DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                //DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                //DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                //DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
                //DtData.Columns.Add(new DataColumn("PPC", typeof(string)));
                //DtData.Columns.Add(new DataColumn("NOC", typeof(string)));
                //DtData.Columns.Add(new DataColumn("Amount", typeof(string)));

                DtData3.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BatchPreFix", typeof(string)));
                DtData3.Columns.Add(new DataColumn("StartingNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("EndingNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData3.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData2.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MfgLocation", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BatchNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BatchQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SerialNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BSlNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData4.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TaxCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ItemCategory", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TaxDiscription", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TaxAmount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));



                DtTax.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                DtTax.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtTax.Columns.Add(new DataColumn("TaxCode", typeof(string)));
                DtTax.Columns.Add(new DataColumn("TaxDescription", typeof(string)));
                DtTax.Columns.Add(new DataColumn("TaxAmount", typeof(string)));


                DtDiscount.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                DtDiscount.Columns.Add(new DataColumn("DisCode", typeof(string)));
                DtDiscount.Columns.Add(new DataColumn("DisName", typeof(string)));
                DtDiscount.Columns.Add(new DataColumn("DisAmount", typeof(string)));
                DtDiscount.Columns.Add(new DataColumn("DisPer", typeof(string)));
                DtDiscount.Columns.Add(new DataColumn("SlNo", typeof(string)));
                

                DtData1.Clear();
                DtData2.Clear();
                DtData3.Clear();
                DtData.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TotalSerialNo()
        {
            try
            {
                double RangeCount = 0;
                double StartNo = 0, EndNo = 0, TotalCount = 0;
                string PreFix = "";
                for (int i = 0; i < GrdInwardSlMain.Rows.Count - 1; i++)
                {
                    PreFix = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                    if (Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value) != "" && Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value) != "0")
                    {
                        if (Convert.ToInt16(PreFix.Length) != 6)
                        {
                            MessageBox.Show("Batch Prefix Should Be Must 6 Digit", SW.strCompanyName);
                            GrdInwardSlMain.Rows[i].Cells[1].Value = "";
                            return;
                        }
                    }
                    StartNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[2].Value);
                    EndNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[3].Value);
                    RangeCount = (Convert.ToDouble(EndNo) - Convert.ToDouble(StartNo)) + 1;
                    TotalCount = TotalCount + RangeCount;
                }
                TxtTotal.Text = TotalCount.ToString();
                if (TxtTotal.Text == "")
                {
                    TxtTotal.Text = "0.0";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            DS = BL.SalesRetSelect("Fill", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "");
            int row = DS.Rows.Count;
            if (row > 0)
            {

                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = DS;
                GrdOperation.Refresh();
            }

              /*  for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["SalesReturnNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = "";
                    GrdOperation.Rows[i].Cells[3].Value = "";
                    GrdOperation.Rows[i].Cells[4].Value = DS.Rows[i]["CustomerCode"].ToString();
                    GrdOperation.Rows[i].Cells[5].Value = SW.SWGet_Name("CustomerName", "ViwAllVendors", "CustomerCode", DS.Rows[i]["CustomerCode"].ToString());
                    
                }*/
            
        }


        private void FillGrid1()
        {
            DataTable DS = new DataTable();
            DS = BL.SalesRetSelect("ShowAll", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "");
            int row = DS.Rows.Count;
            if (row > 0)
            {

                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                SW.SWRowHeaderNo(GrdOperation);
 
            }
            else
            {
                GrdOperation.DataSource = DS;
                GrdOperation.Refresh();
            }

        }


        private void FillPendGrn()
        {
            FlxPendGrn.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.SalesRetSelect("PendGrn", "", TxtLocationCode.Text, "");
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    FlxPendGrn.Rows.Add();
                    FlxPendGrn[i + 1, 1] = DS.Rows[i]["GRNNo"].ToString();
                    FlxPendGrn[i + 1, 2] = Convert.ToDateTime(SW.SWGet_Name("GRNDt", "SalesReturnInspHd", "GRNNo", DS.Rows[i]["GRNNo"].ToString())).ToString("dd/MM/yyyy");
                    FlxPendGrn[i + 1, 3] = DS.Rows[i]["Cust"].ToString();
                    FlxPendGrn[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["Cust"].ToString());
                    FlxPendGrn[i + 1, 5]="Select";
                }
                SW.SWRowHeaderNocomp(FlxPendGrn);
            }
        }
        private void FillSerialNoGridMain(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData3")
                    {
                        GrdInwardSlMain.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData3.Rows[inti]["SalesReturnNo"].ToString() == Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim())) && (DtData3.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value)))
                            {
                                GrdInwardSlMain.Rows.Add();
                                GrdInwardSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchPreFix"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["StartingNo"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["EndingNo"].ToString();

                                intr += 1;
                            }
                        }
                        TotalSerialNo();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInvoiceRange(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtRange")
                    {
                        GrdInwardSlMain.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            GrdInwardSlMain.Rows.Add();
                            GrdInwardSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                            GrdInwardSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                            GrdInwardSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["StartingNo"].ToString();
                            GrdInwardSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["EndingNo"].ToString();

                            intr += 1;
                        }
                        TotalSerialNo();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalesReturn_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRetDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                try
                {
                    TxtRetDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtRetDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtRetDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"); 
                        MessageBox.Show("Sales Return Date Should be Within the Accounting Year");
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_Leave(object sender, EventArgs e)
        {
            try
            {
                // LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheNo_Leave(object sender, EventArgs e)
        {
            try
            {
                //  LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPurOrdNo_Leave(object sender, EventArgs e)
        {
            try
            {
                // LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtScheNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Schedule");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Schedule");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                        e.Handled = true;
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Schedule");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void TxtSupName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSalRet_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSalRet);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalesReturn_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Marketing", "Sales Return");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }

                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                calculate();
                CallAccountDetails();
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SalesReturnHd", "SalesReturnNo", TxtRetNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        if (SW.ChkReverseData("This Sales Return No", "SalesReturnInspHd", "GRNNo", TxtRetNo.Text + "/" + TxtAccYear.Text, "", "", "Sales Return Inspection"))
                        {
                            StrAction = "Update";
                        }
                        else
                        {
                            return;
                        }
                       
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (TxtLocationCode.Text == "")
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }

                    if (txtCustomerCode.Text == "")
                    {
                        MessageBox.Show("Customer Code should not be empty");
                        return;
                    }

                    //if (SW.SWGridValidate(GridInvoice))
                    //{
                        if (Rowcount != 1)
                        {
                            if (ChkInnerQtyLinq() == false)
                            {
                                return;
                            } 
                        }
                        else
                        {
                            if (ChkInnerQty() == false && BtnSubmit.Text == "&Submit")
                            {
                                return;
                            }
                        }

                        //for (int i = 0; i < PopUp.MissingItem.Rows.Count; i++)
                        //{
                        //    if (Convert.ToString(PopUp.MissingItem.Rows[i]["Rate"]) == "")
                        //    {
                        //        MessageBox.Show("Please update your price panel",SW.strCompanyName);
                        //        return;
                        //    }
                        //}

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, StrAction);
                            BtnSubmit.Text = "&Submit";
                            GrdSalRet.Rows.Clear();
                            GrdInwardSerial.Rows.Clear();
                            SW.SWCntrlsClear(this);

                            if (TxtLocationCode.Text == "")
                            {
                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            }
                            CodeGen();
                        }
                    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Sales Return");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSalRet.Rows.Clear();
                    GridInvoice.Rows.Clear();
                    GridDiscountDetails.Rows.Clear();
                    GrdInvoiceTaxDetails.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    DtData1.Clear();
                    DtData2.Clear();
                    DtData3.Clear();
                    DtDiscount.Clear();
                    DtTax.Clear();
                    SW.SWCntrlsClear(this);
                    BtnMissingQty.Enabled = false;
                    MissingQtyValueCal = 0.0;
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    DtData1.Clear();
                    DtData2.Clear();
                    DtData3.Clear();
                    DtData.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    TxtRetDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"); 
                    CodeGen();
                    Rowcount = 1;
                    if (PopUp.MissingItem != null)
                    {
                        PopUp.MissingItem.Rows.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSRetNo.Clear();
                FillGrid1();
                TxtSRetNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SalesReturn");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SalesReturn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SalesReturn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdOperation.Rows.Clear();
                if (TxtSRetNo.Text != "")
                {
                    DataTable DS = new DataTable();
                    //DS = BL.SalesRetSelect("PendGrn", "", TxtLocationCode.Text, "");
                    DS = BL.SalesRetSelect("TextChanged", TxtSRetNo.Text, "", "");
                    int row = DS.Rows.Count;
                    if (row > 0)
                    {

                        GrdOperation.AutoGenerateColumns = false;
                        GrdOperation.DataSource = DS;
                        SW.SWRowHeaderNo(GrdOperation);
                    }
                    else
                    {
                        GrdOperation.DataSource = DS;
                        GrdOperation.Refresh();
                    }


                       /* for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["SalesReturnNo"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                            GrdOperation.Rows[i].Cells[2].Value = DS.Rows[i]["LocationCode"].ToString();
                            GrdOperation.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(GrdOperation.Rows[i].Cells[2].Value));
                        }*/
                    
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
         public void DisplayTaxTable(String InvoiceNo, String Type)
        {
            try
            {

                DtData4 = BL.SalesRetSelect("SelectTaxDetails", InvoiceNo, TxtLocationCode.Text, "");
                GrdInvoiceTaxDetails.Rows.Clear();

                if (DtData4.Rows.Count > 0)
                {
                    GrdInvoiceTaxDetails.Rows.Clear();
                    for (int i = 0; i < DtData4.Rows.Count; i++)
                    {
                        GrdInvoiceTaxDetails.Rows.Add();
                        GrdInvoiceTaxDetails.Rows[i].Cells[0].Value = DtData4.Rows[i]["TaxCode"].ToString();
                        GrdInvoiceTaxDetails.Rows[i].Cells[2].Value = DtData4.Rows[i]["TaxDiscription"].ToString();
                        GrdInvoiceTaxDetails.Rows[i].Cells[3].Value = DtData4.Rows[i]["TaxAmount"].ToString();

                    }
                    TaxTotal();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

         public void DisplayDiscountDetails(String InvoiceNo, String Type)
         {
             try
             {

                 DtDiscount = BL.SalesRetSelect("SelectDisDetails", InvoiceNo, TxtLocationCode.Text, "");


                 if (DtDiscount.Rows.Count > 0)
                 {
                     GridDiscountDetails.Rows.Clear();
                     for (int i = 0; i < DtDiscount.Rows.Count; i++)
                     {
                         GridDiscountDetails.Rows.Add();
                         GridDiscountDetails.Rows[i].Cells[0].Value = DtDiscount.Rows[i]["DisCode"].ToString();
                         GridDiscountDetails.Rows[i].Cells[1].Value = DtDiscount.Rows[i]["DisName"].ToString();
                         GridDiscountDetails.Rows[i].Cells[2].Value = DtDiscount.Rows[i]["DisPer"].ToString();
                         GridDiscountDetails.Rows[i].Cells[3].Value = DtDiscount.Rows[i]["DisAmount"].ToString();
                     }

                 }

             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[2].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[2].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Marketing", "Sales Return");
                       // FrmSalesReturn_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        TxtRetNo.Text = no[0].Substring(no[0].Length - 6, 6);
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplaySerialNo("SelectInner2", sp.ToString());
                        DisplaySerialNoMain("SerialNoMain", sp.ToString());
                        DisplayTaxTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "SelectTaxDetails");
                        DisplayDiscountDetails(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "SelecDisDetails");
                        calculate();
                        CallAccountDetails();
                        TbSupGrn.SelectedTab = Add;
                       

                        SW.SWFormButtonStatus(this, "Update");
                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnSubmit.Enabled = false;
                        }
                        else
                        {
                            BtnSubmit.Enabled = true;
                        }


                        SW.SWFormButtonStatus(this, "Update");
                        //FillInnerGrid();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Marketing", "Sales Return");
                        StrAction = "Delete";

                        SW.SWFormButtonStatus(this, "Delete");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        if (SW.ChkReverseData("This Sales REturn", "SalesReturnInspHd", "GrnNo", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "Sales Return Inpection"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SalesRetSelect("DeleteNew", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatable(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSRetNo.Clear();
                                    FillGrid();

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbSupGrn_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSupGrn.SelectedTab.Text == "Edit")
                {
                    GrdSalRet.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtRetNo.ReadOnly = true;
                    Rowcount = 1;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdSalRet.Rows.Clear();
                        GridInvoice.Rows.Clear();
                        GridDiscountDetails.Rows.Clear();
                        GrdInvoiceTaxDetails.Rows.Clear();
                        GrdAccount.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        DtData1.Clear();
                        DtData2.Clear();
                        DtData3.Clear();
                        DtDiscount.Clear();
                        DtTax.Clear();
                        SW.SWCntrlsClear(this);

                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        Rowcount = 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalesReturn_Activated(object sender, EventArgs e)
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

        private void GrdSalRet_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSalRet);
            }
            catch (Exception ex)
            {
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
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
                LblHp.Visible = true;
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter && TxtLocationCode.Text=="")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.ShowDialog(this);
                        CodeGen();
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && TxtLocationCode.Text == "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void InnerDataDelSerialNo(DataTable DT1, string ItemCode)
        {
            try
            {
                string SalesReturnNo = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData2.Rows[j - 1]["SalesReturnNo"].ToString() == SalesReturnNo && DtData2.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(ItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void InnerDataDelMainSl(DataTable DT1, string ItemCode)
        {
            try
            {
                string SalesReturnNo = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData3.Rows[j - 1]["SalesReturnNo"].ToString() == SalesReturnNo && DtData3.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(ItemCode)))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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

        public void DataTable_Read2()
        {
            InnerDataDelMainSl(DtData3, Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value));
            for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + '/' + TxtAccYear.Text);
                DRow3["ItemCode"] = Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value);
                DRow3["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                DRow3["MfgLocationCode"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                DRow3["BatchPreFix"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                DRow3["StartingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[2].Value);
                DRow3["EndingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[3].Value);
                DRow3["SlNO"] = Convert.ToInt32(i + 1);
                DRow3["RowNo"] = Convert.ToInt32(GrdSalRet.CurrentRow.Index + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                PnlSlNo.Visible = false;
                GrdSalRet.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PnlGrnserial_Paint(object sender, PaintEventArgs e)
        {

        }
        private void calculate()
        {
            TotalAmount();
        }

        private void TxtFrom_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    // CodeGen();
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

        private void TxtFrom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FromLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
            FrmV.ShowDialog(this);
        }

        private void TxtToCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    // CodeGen();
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

        private void TxtToCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
            FrmV.ShowDialog(this);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtInvoiceDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                try
                {
                    TxtInvoiceDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtInvoiceDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtInvoiceDate.Text = "";
                        MessageBox.Show("Refference Date Should be Within the Accounting Year");
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSalRet_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSalRet.CurrentCell.ColumnIndex == 2 || GrdSalRet.CurrentCell.ColumnIndex == 3 ||  GrdSalRet.CurrentCell.ColumnIndex == 7 ||  GrdSalRet.CurrentCell.ColumnIndex == 8)
                {
                    calculate();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSalRet_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSalRet.CurrentCell.ColumnIndex == 2 || GrdSalRet.CurrentCell.ColumnIndex == 3 || GrdSalRet.CurrentCell.ColumnIndex == 7 || GrdSalRet.CurrentCell.ColumnIndex == 8)
                {
                    calculate();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSalRet_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdSalRet, 0, 13);
            }

            int keyCode = (int)Keys.F1;

            if ((int)e.KeyCode == keyCode)
            {
                if (GrdSalRet.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
            }

            string SlType = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value));
            if (SlType == "Yes")
            {
                if ((GrdSalRet.CurrentCell.ColumnIndex == 4 && e.KeyCode == Keys.Enter))
                {
                    PnlSlNo.Visible = true;
                    PnlSlNo.BringToFront();
                    GrdInwardSlMain.Rows.Clear();
                    TxtSlItemCode.Text = Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value);
                    TxtSlItemName.Text = Convert.ToString(GrdSalRet.CurrentRow.Cells[1].Value);
                    TxtSlQty.Text = Convert.ToString(GrdSalRet.CurrentRow.Cells[3].Value);

                    if (DtData3.Rows.Count > 0)
                    {
                        FillSerialNoGridMain(DtData3, "DtData3");
                    }
                }
            }


            if (e.KeyCode == Keys.F2)
            {
                if (GrdSalRet.RowCount > 1)
                {
                    if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String PartCode;
                        PartCode = Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value);
                        InnerDataDelMainSl(DtData3, Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value));
                        InnerDataDelSerialNo(DtData2, PartCode);
                        SW.STRowDeleteNew(GrdSalRet);
                    }
                }
            }
        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {
            if (Rowcount != 1)
            {
                PnlSlNo.Visible = false;
                GrdSalRet.Focus();
            }
            else
            {
                if (TxtSlItemCode.Text != "")
                {
                    if (Convert.ToDouble(TxtSlQty.Text) == Convert.ToDouble(TxtTotal.Text))
                    {
                        string Location = "", Batch = "";
                        double StartNo = 0.0, EndNo = 0.0;

                        if (Math.Round(Convert.ToDouble(TxtSlQty.Text), 0) >= Math.Round(Convert.ToDouble(TxtTotal.Text), 0))
                        {
                            GrdInwardSerial.Rows.Clear();
                            for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
                            {
                                Location = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                                Batch = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                                StartNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[2].Value);
                                EndNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[3].Value);


                                if (ChkInnerSerialNo() == false)
                                {
                                    return;
                                }


                                DataSet DS = new DataSet();
                                int SlCount = 0;

                                string GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtSlItemCode.Text);
                                DS = BL.SalReturnSlNoDatas("ChkSlNoInSalReturn", TxtLocationCode.Text, "", TxtSlItemCode.Text, Batch, StartNo, EndNo, GroupCode, "", Location);
                                int row = DS.Tables[0].Rows.Count;
                                if (row > 0)
                                {
                                    if (DS.Tables[0].Rows[0]["SlCount"] != DBNull.Value)
                                    {
                                        SlCount = Convert.ToInt16(DS.Tables[0].Rows[0]["SlCount"]);
                                    }
                                }


                                if (SlCount > 0)
                                {
                                    MessageBox.Show("Already Inwarded This Row No --> " + Convert.ToInt16(i + 1) + " ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                    return;
                                }

                                GenerateSerialNo(Location, Batch, StartNo, EndNo);

                            }



                            ReadMainSerialNo1(TxtSlItemCode.Text);
                            ReadSerialNo1(TxtSlItemCode.Text);
                            PnlSlNo.Visible = false;
                            GrdSalRet.Focus();
                        }
                        else
                        {
                            MessageBox.Show("Total Qty Not Greaterthen ReceivedQty", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Qty Mismatched", SW.strCompanyName);
                        GrdInwardSlMain.Rows[0].Cells[2].Value = 0;
                        GrdInwardSlMain.Rows[0].Cells[3].Value = 0;
                    }
                }
            }
        }

        public void ReadSerialNo1(string ItemCode)
        {
            InnerDataDelSerialNo(DtData2, ItemCode);
            for (int i = 0; i < GrdInwardSerial.RowCount; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["SalesReturnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + '/' + TxtAccYear.Text);
                DRow2["ItemCode"] = Convert.ToString(ItemCode);
                DRow2["MfgLocation"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[0].Value);
                DRow2["BatchNo"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[1].Value);
                DRow2["BatchQty"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[2].Value);
                DRow2["SerialNo"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[3].Value);
                DRow2["BSlNo"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[4].Value);
                DRow2["SlNO"] = Convert.ToInt32(i + 1);
                DRow2["RowNo"] = Convert.ToInt32(GridInvoice.CurrentRow.Index + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }
        }

        public void ReadMainSerialNo1(string ItemCode)
        {
            InnerDataDelMainSl(DtData3, ItemCode);
            for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["SalesReturnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + '/' + TxtAccYear.Text);
                DRow3["ItemCode"] = Convert.ToString(ItemCode);
                DRow3["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                DRow3["MfgLocationCode"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                DRow3["BatchPreFix"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                DRow3["StartingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[2].Value);
                DRow3["EndingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[3].Value);
                DRow3["SlNO"] = Convert.ToInt32(i + 1);
                DRow3["RowNo"] = Convert.ToInt32(GridInvoice.CurrentRow.Index + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
        }


        private void GenerateSerialNo(String Location, String BatchNo, double StartingNo, double EndingNo)
        {
            try
            {
                double RangeCount = 0;
                int RowCount = 0;
                RangeCount = (Convert.ToDouble(EndingNo) - Convert.ToDouble(StartingNo)) + 1;
                RowCount = GrdInwardSerial.RowCount;

                if (RowCount == 0)
                {
                    GrdInwardSerial.Rows.Clear();
                }
                int i = 0;
                if (RangeCount > 0)
                {
                    while (i < RangeCount)
                    {
                        RowCount = GrdInwardSerial.RowCount;
                        GrdInwardSerial.Rows.Add();
                        GrdInwardSerial.Rows[RowCount - 1].Cells[0].Value = Convert.ToString(Location);
                        GrdInwardSerial.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(BatchNo);
                        GrdInwardSerial.Rows[RowCount - 1].Cells[2].Value = "1";
                        GrdInwardSerial.Rows[RowCount - 1].Cells[3].Value = Convert.ToString(Location) + "-" + BatchNo + "-" + (Convert.ToDouble(StartingNo) + Convert.ToDouble(i));
                        GrdInwardSerial.Rows[RowCount - 1].Cells[4].Value = (Convert.ToDouble(StartingNo) + Convert.ToInt16(i));
                        RowCount++;
                        i++;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ReadSerialNo(DataTable Dt)
        {
            DtData2.Rows.Clear();
            DtAllocate2.Rows.Clear();
           // InnerDataDelSerialNo(DtData2, ItemCode);
            for (int i = 0; i < Dt.Rows.Count; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["SalesReturnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + '/' + TxtAccYear.Text);
                DRow2["ItemCode"] = Convert.ToString(Dt.Rows[i]["ItemCode"]);
                DRow2["MfgLocation"] = Convert.ToString(Dt.Rows[i]["MfgLocationCode"]);
                DRow2["BatchNo"] = Convert.ToString(Dt.Rows[i]["BatchNo"]);
                DRow2["BatchQty"] = Convert.ToString(Dt.Rows[i]["BatchQty"]);
                DRow2["SerialNo"] = Convert.ToString(Dt.Rows[i]["SerialNo"]);
                DRow2["BSlNo"] = Convert.ToString(Dt.Rows[i]["BSlNo"]);
                DRow2["SlNO"] = Convert.ToInt32(i + 1);
                DRow2["RowNo"] = 1;
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }
        }

        public void ReadMainSerialNo(DataTable Dt)
        {
           // InnerDataDelMainSl(DtData3);
            DtData3.Rows.Clear();
            DtAllocate3.Rows.Clear();
            for (int i = 0; i < Dt.Rows.Count; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["SalesReturnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + '/' + TxtAccYear.Text);
                DRow3["ItemCode"] = Convert.ToString(Dt.Rows[i]["ItemCode"]);
                DRow3["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                DRow3["MfgLocationCode"] = Convert.ToString(Dt.Rows[i]["MfgLocationCode"]);
                DRow3["BatchPreFix"] = Convert.ToString(Dt.Rows[i]["BatchPreFix"]);
                DRow3["StartingNo"] = Convert.ToString(Dt.Rows[i]["StartingNo"]);
                DRow3["EndingNo"] = Convert.ToString(Dt.Rows[i]["EndingNo"]);
                DRow3["SlNO"] = Convert.ToInt32(i + 1);
                DRow3["RowNo"] = 1;
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
        }

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            try
            {
                PnlSlNo.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

  
        private bool ChkInnerSerialNo()
        {

            bool ChkQty = true;


            DataSet DS = new DataSet();
            string MfgLocation = "", BatchNo = "", GroupCode = "";
            double StNo = 0.0, EndNo = 0.0;

            for (int i = 0; i < GrdInwardSlMain.Rows.Count - 1; i++)
            {


                MfgLocation = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                BatchNo = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtSlItemCode.Text);
                StNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[2].Value);
                EndNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[3].Value);


                DS = BL.SelectSalesRetSlNo(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, MfgLocation, BatchNo, GroupCode, StNo, EndNo, DtData2, "InnerChk");

                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Result"]) == "OK")
                    {
                        ChkQty = true;
                    }
                    else
                    {
                        MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkQty = false;
                    }
                }
            }
            return ChkQty;
        }

        
        
        
        private void GrdInwardSlMain_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        


        private void GrdInwardSlMain_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdInwardSlMain, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                  if(!string.IsNullOrEmpty(Convert.ToString(GrdInwardSlMain.CurrentCell.ColumnIndex)))
                  {
                    
                    if (GrdInwardSlMain.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BatchLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                    }
                  }
                }
                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdInwardSlMain);

                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdInwardSlMain.Rows.Insert(GrdInwardSlMain.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdInwardSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInwardSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSalRet_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                string SlType = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value));
                if (SlType == "Yes")
                {

                    if (GrdSalRet.CurrentRow.Cells[0].Value.ToString() != "" && GrdSalRet.CurrentRow.Cells[0].Value != null)
                    {
                        if ((GrdSalRet.CurrentCell.ColumnIndex == 3 && Convert.ToDouble(GrdSalRet.CurrentRow.Cells[3].Value) > 0))
                        {
                            PnlSlNo.Visible = true;
                            PnlSlNo.BringToFront();
                            GrdInwardSlMain.ClearSelection();
                            TxtSlItemCode.Text = Convert.ToString(GrdSalRet.CurrentRow.Cells[0].Value);
                            TxtSlItemName.Text = Convert.ToString(GrdSalRet.CurrentRow.Cells[1].Value);
                            TxtSlQty.Text = Convert.ToString(GrdSalRet.CurrentRow.Cells[3].Value);
                            GrdInwardSlMain.Rows.Clear();
                            GrdInwardSlMain.Focus();
                            if (DtData3.Rows.Count > 0)
                            {
                                FillSerialNoGridMain(DtData3, "DtData3");
                            }
                        }
                    }
                }



            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
            }
        }

        private void TotalAmount()
        {
            try
            {
                double Qty = 0, Rate = 0, Amount = 0, TotalQty = 0, TotalAmt = 0;
                for (int i = 0; i < GrdSalRet.Rows.Count - 1; i++)
                {
                    Qty = Convert.ToDouble(GrdSalRet.Rows[i].Cells[3].Value);
                    Rate = Convert.ToDouble(GrdSalRet.Rows[i].Cells[7].Value);
                    Amount = (Qty * Rate);
                    GrdSalRet.Rows[i].Cells[8].Value = Amount.ToString();
                    TotalQty = TotalQty + Qty;
                    TotalAmt = TotalAmt + Amount;
                }

                txtTotalAmount.Text = TotalAmt.ToString();
                txtTotalQty.Text = TotalQty.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
            }
        }

        private void TxtToCode_Leave(object sender, EventArgs e)
        {
            GrdSalRet.Focus();
        }



        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


            for (int i = 0; i < GridInvoice.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ItemCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[0].Value);
                DRow1["ReceivedQty"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[2].Value);
                DTMain.Rows.Add(DRow1);
            }


            DataSet DS = new DataSet();
            DS = BL.CheckInwardInnerQty("", DTMain, DtData2, DtAllocate2, "InnerChk");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["Result"]) == "OK")
                {
                    ChkQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                }
            }
            DTMain.Rows.Clear();
            return ChkQty;
        }

        private void GrdSalRet_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (GrdSalRet.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSalRet_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdSalRet.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtInvoiceDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtInvoiceDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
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
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInvoiceDate_Validated(object sender, EventArgs e)
        {

        }

        private void txtCustomerCode_KeyDown_1(object sender, KeyEventArgs e)
        {

        }

        private void TxtInvoiceDate_Leave(object sender, EventArgs e)
        {
             
        }

        private void GrdSalRet_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {

        }

        private void TxtRetDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS5, lbldate1, 0);
                lbldate1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtRetDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtRetDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate1.Visible = false;
                if (TxtRetDate.Text.Length < 10)
                {
                    SW.IsDate(TxtRetDate.Text);
                    TxtRetDate.Clear();
                    TxtRetDate.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridInvoice.CurrentCell.ColumnIndex == 0)
                {
                    if (TxtInvoiceNo.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Invoice No should not be empty",SW.strCompanyName);
                    }
                }
                if (GridInvoice.CurrentCell.ColumnIndex == 10)
                {
                    Callsearch("Tax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
                if (GridInvoice.CurrentCell.ColumnIndex == 28)
                {
                    Callsearch("RatTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PndQty()
        {

                if ((GridInvoice.CurrentCell.ColumnIndex == 2 && Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > 0))
                {
                    DataSet DS = new DataSet();
                    DS = BL.SalesRetSelectDataset("FillGrnCheck", GridInvoice.CurrentRow.Cells[0].Value.ToString(), TxtInvoiceNo.Text, "");
                    if (StrAction == "Save")
                    {
                        //if (Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > Convert.ToDouble(DS.Tables[1].Rows[0]["Qty"].ToString()))
                        //{
                        //    MessageBox.Show("Pnd Invoice Qty :" + Convert.ToDouble(DS.Tables[1].Rows[0]["Qty"].ToString()));
                        //    GridInvoice.CurrentRow.Cells[2].Value = 0.00;
                        //    return;
                        //}

                        //if (Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString()))
                        //{
                        //    MessageBox.Show("Pnd Qty :" + Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString()));
                        //    GridInvoice.CurrentRow.Cells[2].Value = 0.00;
                        //    return;
                        //}
                    }
                    else if (StrAction == "Update")
                    {
                        double oldQty = 0.00;
                        oldQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("ReceivedQty", "Tbl_SalesReturnDt", "SalesReturnNo", TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text, "ItemCode", GridInvoice.CurrentRow.Cells[0].Value.ToString()));
                        if (DS.Tables[1].Rows.Count > 0)
                        {
                            if (Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > Convert.ToDouble(DS.Tables[1].Rows[0]["Qty"].ToString()) + oldQty)
                            {
                                double Datapnd = (Convert.ToDouble(DS.Tables[1].Rows[0]["Qty"].ToString()) + oldQty);
                                MessageBox.Show("Pnd Invoice Qty :" + Datapnd);
                                GridInvoice.CurrentRow.Cells[2].Value = 0.00;
                                return;
                            }
                        }
                        else
                        {
                            if (Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > oldQty)
                            {
                                MessageBox.Show("Pnd Invoice Qty :" + oldQty);
                                GridInvoice.CurrentRow.Cells[2].Value = 0.00;
                                return;
                            }
                        }

                        if (DS.Tables[0].Rows.Count > 0)
                        {
                            if (Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > (Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString()) + oldQty))
                            {
                                double Datapnd = (Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString()) + oldQty);
                                MessageBox.Show("Pnd Qty :" + Datapnd);
                                GridInvoice.CurrentRow.Cells[2].Value = 0.00;
                                return;
                            }
                        }
                        else
                        {
                            if (Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) >  oldQty)
                            {
                                double Datapnd = oldQty;
                                MessageBox.Show("Pnd Qty :" + Datapnd);
                                GridInvoice.CurrentRow.Cells[2].Value = 0.00;
                                return;
                            }
                        }

                    }
                }
            
        }


        private void GridInvoice_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            PndQty();
            string SlType = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value));
            if (SlType == "Yes")
            {
                if (GridInvoice.CurrentRow.Cells[0].Value.ToString() != "" && GridInvoice.CurrentRow.Cells[0].Value != null)
                {
                    if ((GridInvoice.CurrentCell.ColumnIndex == 2 && Convert.ToDouble(GridInvoice.CurrentRow.Cells[2].Value) > 0))
                    {
                        PnlSlNo.Visible = true;
                        PnlSlNo.BringToFront();
                        GrdInwardSlMain.ClearSelection();
                        TxtSlItemCode.Text = Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value);
                        TxtSlItemName.Text = Convert.ToString(GridInvoice.CurrentRow.Cells[1].Value);
                        TxtSlQty.Text = Convert.ToString(GridInvoice.CurrentRow.Cells[2].Value);
                        GrdInwardSlMain.Rows.Clear();
                        GrdInwardSlMain.Focus();
                        if (DtData3.Rows.Count > 0)
                        {
                            FillSerialNoGridMain(DtData3, "DtData3");
                        }
                    }
                }
            }  

            if (GridInvoice.CurrentCell.ColumnIndex > 1)
            {
                SubTotal();
                TaxTotal();
                CallAccountDetails();
            }
        }

        private void GridInvoice_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                   if (GridInvoice.CurrentCell.ColumnIndex == 30)
                {
                    TaxTotal();
                }

 

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                 
                if (GridInvoice.CurrentCell.ColumnIndex == 28)
                {
                    TaxTotal();
                }



            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridInvoice, 0, 13);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    if (Rowcount != 1)
                    {
                        string SlType = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value));
                        if (SlType == "Yes")
                        {
                            if ((GridInvoice.CurrentCell.ColumnIndex == 3 && e.KeyCode == Keys.Enter))
                            {
                                PnlSlNo.Visible = true;
                                PnlSlNo.BringToFront();
                                GrdInwardSlMain.Rows.Clear();
                                TxtSlItemCode.Text = Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value);
                                TxtSlItemName.Text = Convert.ToString(GridInvoice.CurrentRow.Cells[1].Value);
                                TxtSlQty.Text = Convert.ToString(GridInvoice.CurrentRow.Cells[2].Value);

                                if (DtData3.Rows.Count > 0)
                                {
                                    FillSerialNoGridMain(DtData3, "DtData3");
                                }
                            }
                        }

                    }   
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GridInvoice.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtInvoiceNo.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Invoice No should not be empty", SW.strCompanyName);
                        }
                    }
                    if (GridInvoice.CurrentCell.ColumnIndex == 10)
                    {
                        Callsearch("Tax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                    }
                    if (GridInvoice.CurrentCell.ColumnIndex == 28)
                    {
                        Callsearch("RatTax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                    }

                }


                if (GridInvoice.CurrentCell.ColumnIndex > 1)
                {
                    SubTotal();
                }

                else if (GridInvoice.CurrentCell.ColumnIndex == 10)
                {
                    //ChkStockQty();
                }

                if (e.KeyCode == Keys.F2)
                {
                    if (GridInvoice.RowCount > 1)
                    {
                        String PartCode;
                        PartCode = Convert.ToString(GridInvoice.CurrentRow.Cells[0].Value);
                        SW.STRowDelete(GridInvoice);
                        InnerDataDelMainSl(DtData3,PartCode);
                        InnerDataDelSerialNo(DtData2, PartCode);

                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridInvoice.Rows.Insert(GridInvoice.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridInvoice);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            SubTotal();
            TaxTotal();
        }

        private void GridInvoice_Leave(object sender, EventArgs e)
        {
            try
            {
                SubTotal();
                //ChkStockQty();
                TaxTotal();
                CallAccountDetails();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridInvoice);
                if (GridInvoice.Rows.Count > 0)
                {
                    SubTotal();
                    TaxTotal();
                    DisCountAmountDetails();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridInvoice);
                if (GridInvoice.Rows.Count > 0)
                {
                    SubTotal();
                    TaxTotal();
                    DisCountAmountDetails();
                }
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
                if (Rowcount != 1)
                {
                    if (ChkInnerQtyLinq() == false)
                    {
                        return;
                    } 
                }
                SubTotal();
                //ChkStockQty();
                TaxTotal();
                CallAccountDetails();
                if (Convert.ToDouble(TxtDisAmt.Text) > 0 && string.IsNullOrEmpty(Convert.ToString(GridDiscountDetails.Rows[0].Cells[1].Value)))
                {
                    GridDiscountDetails.Rows.Add();
                    GridDiscountDetails.Rows[0].Cells[3].Value = "0.0";
                    GridDiscountDetails.Rows[0].Cells[0].Value = "A00395";
                    GridDiscountDetails.Rows[0].Cells[1].Value = "SCHEME DISCOUNT";
                    GridDiscountDetails.Rows[0].Cells[2].Value = "0";
                    GridDiscountDetails.Rows[0].Cells[3].Value = TxtDisAmt.Text;
                }


                if (Convert.ToString(GridDiscountDetails.Rows[0].Cells[1].Value) == "SCHEME DISCOUNT")
                {
                    GridDiscountDetails.Rows[0].Cells[0].Value = "A00395";
                    GridDiscountDetails.Rows[0].Cells[1].Value = "SCHEME DISCOUNT";
                    GridDiscountDetails.Rows[0].Cells[3].Value = TxtDisAmt.Text;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TaxTotal()
        {
            DataRow DRTaxRow = null;

            DtTax.Clear();
            DtTaxAllocate.Clear();

            for (int i = 0; i < GridInvoice.RowCount - 1; i++)
            {
                if (Convert.ToString(GridInvoice.Rows[i].Cells[0].Value) != "")
                {

                    if (Convert.ToDouble(GridInvoice.Rows[i].Cells[13].Value) > 0 || Convert.ToDouble(GridInvoice.Rows[i].Cells[16].Value) > 0 || Convert.ToDouble(GridInvoice.Rows[i].Cells[19].Value) > 0 || Convert.ToDouble(GridInvoice.Rows[i].Cells[30].Value) > 0)
                    {

                        DRTaxRow = DtTax.NewRow();
                        DRTaxRow["SalesReturnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + '/' + TxtAccYear.Text);
                        DRTaxRow["ProductCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[0].Value);

                        if (Convert.ToDouble(GridInvoice.Rows[i].Cells[13].Value) > 0)
                        {
                            DRTaxRow["TaxCode"] = SW.SWGetTblFld("AccCode1", "Tbl_TaxMaster", "TaxCode", Convert.ToString(GridInvoice.Rows[i].Cells[11].Value), "", "", "", "");
                            DRTaxRow["TaxDescription"] = SW.SWGetTblFld("SDescription1", "Tbl_TaxMaster", "TaxCode", Convert.ToString(GridInvoice.Rows[i].Cells[11].Value), "", "", "", "");
                            DRTaxRow["TaxAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[13].Value) + Convert.ToDouble(GridInvoice.Rows[i].Cells[14].Value);
                            DtTax.Rows.Add(DRTaxRow);
                            DRTaxRow = DtTax.NewRow();

                        }

                        if (Convert.ToDouble(GridInvoice.Rows[i].Cells[16].Value) > 0)
                        {
                            DRTaxRow["TaxCode"] = SW.SWGetTblFld("AccCode2", "Tbl_TaxMaster", "TaxCode", Convert.ToString(GridInvoice.Rows[i].Cells[11].Value), "", "", "", "");
                            DRTaxRow["TaxDescription"] = SW.SWGetTblFld("SDescription2", "Tbl_TaxMaster", "TaxCode", Convert.ToString(GridInvoice.Rows[i].Cells[11].Value), "", "", "", "");
                            DRTaxRow["TaxAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[16].Value);
                            DtTax.Rows.Add(DRTaxRow);
                            DRTaxRow = DtTax.NewRow();

                        }

                        if (Convert.ToDouble(GridInvoice.Rows[i].Cells[18].Value) > 0)
                        {
                            DRTaxRow["TaxCode"] = SW.SWGetTblFld("AccCode3", "Tbl_TaxMaster", "TaxCode", Convert.ToString(GridInvoice.Rows[i].Cells[11].Value), "", "", "", "");
                            DRTaxRow["TaxDescription"] = SW.SWGetTblFld("SDescription3", "Tbl_TaxMaster", "TaxCode", Convert.ToString(GridInvoice.Rows[i].Cells[11].Value), "", "", "", "");
                            DRTaxRow["TaxAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[18].Value);
                            DtTax.Rows.Add(DRTaxRow);
                            DRTaxRow = DtTax.NewRow();

                        }

                        if (Convert.ToDouble(GridInvoice.Rows[i].Cells[30].Value) > 0)
                        {
                            DRTaxRow["TaxCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[29].Value);
                            DRTaxRow["TaxDescription"] = SW.SWGetTblFld("SDescription1", "Tbl_TaxMaster", "AccCode1", Convert.ToString(GridInvoice.Rows[i].Cells[29].Value), "", "", "", "");
                            DRTaxRow["TaxAmount"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[30].Value);
                            DtTax.Rows.Add(DRTaxRow);

                        }


                        DtTaxAllocate = DtTax;

                    }


                }
            }


            if (DtTaxAllocate.Rows.Count > 0)
            {
                DataTable DtDisplay = new DataTable();
                DtDisplay = BL.InvoiceTax(Convert.ToString(TxtLocationCode.Text + "/" + TxtRetNo.Text + "/" + TxtAccYear), DtTaxAllocate);
                if (DtDisplay.Rows.Count > 0)
                {
                    GrdInvoiceTaxDetails.Rows.Clear();
                    for (int i = 0; i < DtDisplay.Rows.Count; i++)
                    {
                        GrdInvoiceTaxDetails.Rows.Add();
                        GrdInvoiceTaxDetails.Rows[i].Cells[0].Value = DtDisplay.Rows[i]["TaxCode"].ToString();
                        GrdInvoiceTaxDetails.Rows[i].Cells[2].Value = DtDisplay.Rows[i]["TaxDescription"].ToString();
                        if (Convert.ToString(DtDisplay.Rows[i]["TaxAmount"]) != "")
                        {
                            GrdInvoiceTaxDetails.Rows[i].Cells[3].Value = Math.Round(Convert.ToDouble(DtDisplay.Rows[i]["TaxAmount"].ToString()), 0);
                        }
                        else
                        {
                            GrdInvoiceTaxDetails.Rows[i].Cells[3].Value = DtDisplay.Rows[i]["TaxAmount"].ToString();

                        }
                        GrdInvoiceTaxDetails.Rows[i].Cells[4].Value = "0.0";
                    }
                }

            }


        }

        private void SubTotal()
        {
            Double Qty, Rate, GridAmount, TotAmt = 0, Value, schemeAmount = 0, SpclDisPer1, SpclDisAmt, SpclDisPer2, SpclDisAmt2, NetTaxValue, RateOfTax, TaxAmount, TotalSpclDisAmt1 = 0, AdditionalDuty = 0;
            Double ShemeQty = 0, CashDisPer = 0, CashDisAmt = 0, TaxTotalAmt = 0, TotalEd = 0, AccVal = 0, Subtotal = 0, TotalAmount = 0, TotalSpclDisAmt2 = 0;
            double PPC = 0, AccRate = 0, AccValue = 0, EdPer = 0,_EdPer=0,_TotTaxAmt=0, CessPer = 0, ShPer = 0, EdAmt = 0, CessAmt = 0, ShAmt = 0, TotalCashDis = 0, TotalSchDis = 0, BasicValue = 0;
               Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, 
                    CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00;
            for (int i = 0; i < GridInvoice.RowCount - 1; i++)
            {
                Qty = Convert.ToDouble(GridInvoice.Rows[i].Cells[2].Value);

                PPC = Convert.ToDouble(GridInvoice.Rows[i].Cells[4].Value);
                GridInvoice.Rows[i].Cells[5].Value = Math.Round(Convert.ToDouble(Qty / PPC), 2);


                Rate = Convert.ToDouble(GridInvoice.Rows[i].Cells[6].Value);
                Value = Convert.ToDouble(Qty * Rate);
                GridInvoice.Rows[i].Cells[7].Value = Value.ToString();


                AccRate = Convert.ToDouble(GridInvoice.Rows[i].Cells[8].Value);
                AccValue = Convert.ToDouble(Qty * AccRate);
                GridInvoice.Rows[i].Cells[9].Value = AccValue.ToString();


                EdPer = Convert.ToDouble(GridInvoice.Rows[i].Cells[12].Value);
                AdditionalDuty = Convert.ToDouble(GridInvoice.Rows[i].Cells[14].Value);
                CessPer = Convert.ToDouble(GridInvoice.Rows[i].Cells[15].Value);
                ShPer = Convert.ToDouble(GridInvoice.Rows[i].Cells[17].Value);

                if (Convert.ToString(GridInvoice.Rows[i].Cells[32].Value) != null || Convert.ToString(GridInvoice.Rows[i].Cells[32].Value) != "")
                {
                    _EdPer = Convert.ToDouble(GridInvoice.Rows[i].Cells[32].Value);
                    if (_EdPer > 100)
                    {
                        MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                     GridInvoice.Rows[i].Cells[32].Value = "0.00";
                    }
                    else
                    {
                        if (LState == VState)
                        {
                            GST = Math.Round(Convert.ToDouble(GridInvoice.Rows[i].Cells[32].Value) / 2, 2);
                            GST1 = 0.00;
                        }
                        else
                        {
                            GST = 0.00;
                            // GST1 = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 26]),2);
                            GST1 = Math.Round(Convert.ToDouble(GridInvoice.Rows[i].Cells[32].Value), 2);
                        }
                        ////_EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                        //_EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) / 100);
                        //GridInvoice[i + 1, 22] = _EdAmt.ToString("0.00");



                        //if (LState == VState)
                        //{

                        //    GST = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 32]) / 2);
                        //    GST1 = 0.00;
                        //}
                        //else
                        //{
                        //    GST1 = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 32]));
                        //    GST = 0.00;
                        //}
                    }
                }
                else
                {
                    GST = 0.00;
                    GST1 = 0.00;
                }









                 GridInvoice.Rows[i].Cells[33].Value = GST.ToString("0.00");
                 GridInvoice.Rows[i].Cells[35].Value = GST.ToString("0.00");
                 GridInvoice.Rows[i].Cells[37].Value = GST1.ToString("0.00");
                 GridInvoice.Rows[i].Cells[34].Value = Math.Round(((Value * GST) / 100), 2);
                 GridInvoice.Rows[i].Cells[36].Value = Math.Round(((Value * GST) / 100), 2);
                 GridInvoice.Rows[i].Cells[38].Value = Math.Round(((Value * GST1) / 100), 2);
                CGST = Math.Round(CGST +((Value * GST) / 100), 2);
                SGST = Math.Round(SGST + ((Value * GST) / 100), 2);
                IGST = Math.Round(IGST + ((Value * GST1) / 100), 2);
                UTGST = 0.00;

                _Tax = Convert.ToDouble(GridInvoice.Rows[i].Cells[34].Value) + Convert.ToDouble(GridInvoice.Rows[i].Cells[36].Value) + Convert.ToDouble(GridInvoice.Rows[i].Cells[38].Value) + Convert.ToDouble(GridInvoice.Rows[i].Cells[40].Value);
                //if (Convert.ToString(GridInvoice[i + 1, 24]) != null || Convert.ToString(GridInvoice[i + 1, 24]) != "")
                //{

                _TotTaxAmt = Value + _Tax;
               GridInvoice.Rows[i].Cells[41].Value = _TotTaxAmt.ToString("0.00");

                EdAmt = Math.Round(AccValue * EdPer / 100, 0);

                GridInvoice.Rows[i].Cells[13].Value = EdAmt.ToString();

                GridInvoice.Rows[i].Cells[16].Value = Math.Round((EdAmt + AdditionalDuty) * CessPer / 100, 0);
                GridInvoice.Rows[i].Cells[18].Value = Math.Round((EdAmt + AdditionalDuty) * ShPer / 100, 0);

                CessAmt = Convert.ToDouble(GridInvoice.Rows[i].Cells[16].Value);
                ShAmt = Convert.ToDouble(GridInvoice.Rows[i].Cells[18].Value);

                TotalEd = EdAmt + AdditionalDuty + CessAmt + ShAmt;



                ShemeQty = Convert.ToDouble(GridInvoice.Rows[i].Cells[19].Value);

                if (ShemeQty > 0)
                {
                    schemeAmount = Math.Round(Convert.ToDouble((ShemeQty * Rate) + ((TotalEd / Qty) * ShemeQty)), 0);
                    GridInvoice.Rows[i].Cells[20].Value = schemeAmount.ToString();
                }
                else
                {
                    GridInvoice.Rows[i].Cells[20].Value = "0.0";
                    schemeAmount = 0;
                }

                SpclDisPer1 = Convert.ToDouble(GridInvoice.Rows[i].Cells[21].Value);

                if (SpclDisPer1 > 0)
                {
                    GridInvoice.Rows[i].Cells[22].Value = Convert.ToDouble((Value - schemeAmount) * SpclDisPer1 / 100);
                }
                else
                {
                    GridInvoice.Rows[i].Cells[22].Value = "0.0";
                }

                SpclDisAmt = Math.Round(Convert.ToDouble(GridInvoice.Rows[i].Cells[22].Value), 0);
                SpclDisPer2 = Convert.ToDouble(GridInvoice.Rows[i].Cells[23].Value);

                if (SpclDisPer2 > 0)
                {
                    GridInvoice.Rows[i].Cells[24].Value = Convert.ToDouble((Value - (schemeAmount + SpclDisAmt)) * SpclDisPer2 / 100);
                }

                else
                {
                    GridInvoice.Rows[i].Cells[24].Value = "0.0";
                }

                SpclDisAmt2 = Math.Round(Convert.ToDouble(GridInvoice.Rows[i].Cells[24].Value), 0);


                CashDisPer = Convert.ToDouble(GridInvoice.Rows[i].Cells[25].Value);
                //CashDisAmt = Convert.ToDouble(( (Value+TotalEd) - (schemeAmount + OTDis)) * CashDisPer / 100);
                CashDisAmt = Math.Round(Convert.ToDouble(((Value + TotalEd) - (schemeAmount + SpclDisAmt + SpclDisAmt2)) * CashDisPer / 100), 0);

                GridInvoice.Rows[i].Cells[26].Value = CashDisAmt.ToString();



                // NetTaxValue = Convert.ToDouble(Value - (schemeAmount + OTDis + CashDisAmt));
                NetTaxValue = Convert.ToDouble((Value + TotalEd) - (schemeAmount + SpclDisAmt + SpclDisAmt2 + CashDisAmt));

                GridInvoice.Rows[i].Cells[27].Value = NetTaxValue.ToString();

                RateOfTax = Convert.ToDouble(GridInvoice.Rows[i].Cells[28].Value);
                // TaxAmount = Convert.ToDouble((NetTaxValue) * RateOfTax / 100);
                TaxAmount = Math.Round(Convert.ToDouble((NetTaxValue) * RateOfTax / 100), 0);

                GridInvoice.Rows[i].Cells[30].Value = TaxAmount.ToString();
                GridInvoice.Rows[i].Cells[31].Value = Convert.ToDouble(NetTaxValue + TaxAmount);

                GridAmount = Convert.ToDouble(GridInvoice.Rows[i].Cells[31].Value);

                TotalSpclDisAmt1 = TotalSpclDisAmt1 + SpclDisAmt;
                TotalSpclDisAmt2 = TotalSpclDisAmt2 + SpclDisAmt2;

               

                TotalAmount = TotalAmount + GridAmount;
                TotAmt = TotAmt + Value;
                TaxTotalAmt = TaxTotalAmt + TaxAmount;
                AccVal = AccVal + AccValue;
                TotalCashDis = TotalCashDis + CashDisAmt;
                TotalSchDis = TotalSchDis + schemeAmount;
                Subtotal = Subtotal + (Value + TotalEd);
                BasicValue = BasicValue + Value;

            }
            GrdTax.Rows.Count = 1;
            if (CGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = CGST.ToString("0.00");
            }
            if (SGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = SGST.ToString("0.00");
            }
            if (IGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = IGST.ToString("0.00");
            }
            if (UTGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = UTGST.ToString("0.00");
            }
            SW.SWRowHeaderNocomp(GrdTax);
           
            TxtMissingSpare.Text = "0.00";
            if ( PopUp.MissingItem!=null )
            {
                if (PopUp.MissingItem.Rows.Count > 0)
                {
                    object MissingQtyValue = PopUp.MissingItem.Compute("Sum(Amount)", "Select='1'");
                    if (Convert.ToString(MissingQtyValue) != "")
                    {
                        MissingQtyValueCal = Convert.ToDouble(MissingQtyValue);
                    }
                    else
                    {
                        MissingQtyValueCal = 0.00;
                    }
                    TxtMissingSpare.Text =Math.Round(MissingQtyValueCal,0).ToString();
                    MissingQtyValueCal = Math.Round((MissingQtyValueCal * MissingQtyPer) / 100, 0);
                }
            }
            TxtProductTotal.Text = TotAmt.ToString();
            txtTotalTaxAmt.Text = TaxTotalAmt.ToString();
            TxtDisAmt.Text = TotalSchDis.ToString();
            txtCashDiscount.Text = TotalCashDis.ToString();
            //TxtTaxAmt.Text = Math.Round((TaxTotalAmt - MissingQtyValueCal),0).ToString();
            TxtTaxAmt.Text = Math.Round(Convert.ToDouble(CGST + SGST + IGST + UTGST), 2).ToString();
            TxtSubTot.Text = Subtotal.ToString();

            //txtTotalAmount.Text = Convert.ToString(TotalAmount + Convert.ToDouble(TxtMissingSpare.Text) + Convert.ToDouble(TxtTaxAmt.Text));
            txtTotalAmount.Text = Convert.ToString(TotalAmount - MissingQtyValueCal);
            TxtSpclDisAmt1.Text = TotalSpclDisAmt1.ToString();
            txtSplDiscount2.Text = TotalSpclDisAmt2.ToString();




            if (Convert.ToString(GridDiscountDetails.Rows[0].Cells[1].Value) == "SCHEME DISCOUNT")
            {
                GridDiscountDetails.Rows[0].Cells[3].Value = TxtDisAmt.Text;
            }
            else if (Convert.ToDouble(TxtDisAmt.Text) > 0)
            {
                GridDiscountDetails.Rows.Clear();
                GridDiscountDetails.Rows.Add();
                GridDiscountDetails.Rows[0].Cells[3].Value = "0.0";
                GridDiscountDetails.Rows[0].Cells[0].Value = "A00395";
                GridDiscountDetails.Rows[0].Cells[1].Value = "SCHEME DISCOUNT";
                GridDiscountDetails.Rows[0].Cells[2].Value = "0";
                GridDiscountDetails.Rows[0].Cells[3].Value = TxtDisAmt.Text;
            }


            CalculateNetTotal();
        }

        private void DisCountAmountDetails()
        {
            int SplCount = 0;

            for (int i = 0; i < GridDiscountDetails.RowCount - 1; i++)
            {
                string DiscountType = SW.SWGet_Name("DiscountType", "Tbl_DiscountMaster", "DiscountCode", Convert.ToString(GridDiscountDetails.Rows[i].Cells[0].Value));


                if (DiscountType == "Special")
                {

                    string DisCode1 = Convert.ToString(GridDiscountDetails.Rows[i].Cells[0].Value);
                    if (SW.SWGet_Name("DiscountType", "Tbl_DiscountMaster", "DiscountCode", DisCode1) == "Special")
                    {
                        SplCount = SplCount + 1;
                    }

                }


                if (DiscountType == "Cash" || DiscountType == "Special")
                {
                    if (DiscountType == "Cash")
                    {
                        GridDiscountDetails.Rows[i].Cells[3].Value = txtCashDiscount.Text;
                    }

                    if (DiscountType == "Special" && SplCount == 1)
                    {
                        GridDiscountDetails.Rows[i].Cells[3].Value = TxtSpclDisAmt1.Text;
                    }
                    if (DiscountType == "Special" && SplCount > 1)
                    {

                        GridDiscountDetails.Rows[i].Cells[3].Value = txtSplDiscount2.Text;
                    }


                }


            }

        }
        private void CalculateNetTotal()
        {
            try
            {
                Digit();
                double Qty = Convert.ToDouble(GridInvoice.Rows[0].Cells[2].Value);
                // String chkPF = SW.SWGetTblFld("ChkPF", "Tbl_CustPoDt", "WoNo", PoNo, "PartCode", PartNo, "", "");

                if (TxtProductTotal.Text != "0.00")
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    //if (CboInvType.Text == "Taxable" )
                    //{

                    //if (TxtDiscount.Text != "")
                    //{
                    //    Double DisPer = Convert.ToDouble(TxtDiscount.Text);
                    //    Double DisAmt = DisPer * ((Convert.ToDouble(TxtProductTotal.Text)) / 100);
                    //    TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                    //}
                    //if (TxtPackPer.Text != "")
                    //{
                    //    Double PFPer = Convert.ToDouble(TxtPackPer.Text);
                    //    Double DisPer = Convert.ToDouble(TxtDiscount.Text);
                    //    double PFAmt = PFPer * ((Convert.ToDouble(TxtProductTotal.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    TxtPackAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                    //}
                    //if (TxtEd.Text != "")
                    //{
                    //    Double Edper = Convert.ToDouble(TxtEd.Text);
                    //    Double Ed = Edper * ((Convert.ToDouble(TxtProductTotal.Text) + Convert.ToDouble(TxtPackAmt.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    TxtEdAmt.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                    //}
                    //if (TxtCess.Text != "")
                    //{
                    //    float Cessper = float.Parse(TxtCess.Text);
                    //    Double CessAmt = Cessper * ((Convert.ToDouble(TxtEdAmt.Text)) / 100);
                    //    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                    //}
                    //if (TxtShCess.Text != "")
                    //{
                    //    float SHper = float.Parse(TxtShCess.Text);
                    //    Double ShAmt = SHper * ((Convert.ToDouble(TxtEdAmt.Text)) / 100);
                    //    TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                    //}
                    //if (TxtTaxPer.Text != "")
                    //{
                    //    float TaxPer = float.Parse(TxtTaxPer.Text);
                    //    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtProductTotal.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtEdAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    TxtTaxAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                    //}

                    /// NetAmt = (Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtEdAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtTaxAmt.Text) + -Convert.ToDouble(TxtDisAmt.Text));



                    // NetAmt = (Convert.ToDouble(TxtProductTotal.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtEdAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDisAmt.Text));



                    //TxtGrand.Text = STCOM.STRndFormatNo(NetAmt, 2).ToString();

                    //if (ChkRound.Checked == true)
                    //{
                    //    TxtGrand.Text = STCOM.STRndFormatNo(rndamt, 0).ToString();
                    //}

                    //TxtGrand.Text = STCOM.STRndFormatNo(rndamt, 2).ToString();

                    Double NetAmt;


                    //TxtTaxAmt.Text = txtTotalTaxAmt.Text;
                    if (txtTotalAmount.Text == "")
                    {
                        txtTotalAmount.Text = "0.0";

                    }
                    
                    if (TxtMissingSpare.Text == "")
                    {
                        TxtMissingSpare.Text = "0.00";
                    }

                    if (TxtTaxAmt.Text == "")
                    {
                        TxtTaxAmt.Text = "0.00";
                    }

                    NetAmt = (Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtTaxAmt.Text));  
                    TxtNetTot.Text = NetAmt.ToString();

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
                    TxtGrand.Text = rndamt.ToString();
                    CallAccountDetails();


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CallAccountDetails()
        {
            GrdAccount.Rows.Clear();
            int intCount = 0;


            GrdAccount.Rows.Add();
            GrdAccount.Rows[intCount].Cells[0].Value = "BY";
            GrdAccount.Rows[intCount].Cells[1].Value = txtCustomerCode.Text;
            GrdAccount.Rows[intCount].Cells[2].Value = txtCustomerName.Text;
            GrdAccount.Rows[intCount].Cells[3].Value = "0.00";
            GrdAccount.Rows[intCount].Cells[4].Value = TxtRndAmt.Text;
            intCount = intCount + 1;

                
            if (GridDiscountDetails.Rows.Count == 1)
            {
                GridDiscountDetails.Rows.Clear();

                if (txtCashDiscount.Text == "") txtCashDiscount.Text = "0.0";
                if (TxtDisAmt.Text == "") TxtDisAmt.Text = "0.0";


                if (Convert.ToDouble(TxtDisAmt.Text) > 0)
                {
                    GridDiscountDetails.Rows.Add();
                    GridDiscountDetails.Rows[0].Cells[0].Value = "A00395";
                    GridDiscountDetails.Rows[0].Cells[1].Value = "SCHEME DISCOUNT";
                    GridDiscountDetails.Rows[0].Cells[3].Value = TxtDisAmt.Text;
                    if (Convert.ToDouble(txtCashDiscount.Text) > 0)
                    {
                        GridDiscountDetails.Rows.Add();
                        GridDiscountDetails.Rows[1].Cells[0].Value = "A00393";
                        GridDiscountDetails.Rows[1].Cells[1].Value = "CASH DISCOUNT @ 3%";
                        GridDiscountDetails.Rows[1].Cells[3].Value = txtCashDiscount.Text;
                    }

                }
            }

            for (int i = 0; i < GridDiscountDetails.Rows.Count - 1; i++)
            {

                GrdAccount.Rows.Add();
                GrdAccount.Rows[intCount].Cells[0].Value = "BY";
                GrdAccount.Rows[intCount].Cells[1].Value = GridDiscountDetails.Rows[i].Cells[0].Value;
                GrdAccount.Rows[intCount].Cells[2].Value = GridDiscountDetails.Rows[i].Cells[1].Value;
                GrdAccount.Rows[intCount].Cells[3].Value = "0.00";
                GrdAccount.Rows[intCount].Cells[4].Value = GridDiscountDetails.Rows[i].Cells[3].Value;
                intCount = intCount + 1;
            }

            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                GrdAccount.Rows.Add();
                GrdAccount.Rows[intCount].Cells[0].Value = "TO";
                GrdAccount.Rows[intCount].Cells[1].Value = GridInvoice.Rows[i].Cells[0].Value;
                GrdAccount.Rows[intCount].Cells[2].Value = GridInvoice.Rows[i].Cells[1].Value;
                GrdAccount.Rows[intCount].Cells[3].Value = GridInvoice.Rows[i].Cells[7].Value;
                GrdAccount.Rows[intCount].Cells[4].Value = "0.00";
                intCount = intCount + 1;

            }

            for (int i = 0; i < GrdInvoiceTaxDetails.Rows.Count - 1; i++)
            {
                GrdAccount.Rows.Add();
                GrdAccount.Rows[intCount].Cells[0].Value = "TO";
                GrdAccount.Rows[intCount].Cells[1].Value = GrdInvoiceTaxDetails.Rows[i].Cells[0].Value.ToString();
                GrdAccount.Rows[intCount].Cells[2].Value = GrdInvoiceTaxDetails.Rows[i].Cells[2].Value.ToString();
                GrdAccount.Rows[intCount].Cells[3].Value = GrdInvoiceTaxDetails.Rows[i].Cells[3].Value.ToString();
                GrdAccount.Rows[intCount].Cells[4].Value = "0.00";
                intCount = intCount + 1;
            }

            if (txtRoundOff.Text == "") txtRoundOff.Text = "0";
            if (Convert.ToDouble(txtRoundOff.Text) > 0)
            {
                GrdAccount.Rows.Add();
                GrdAccount.Rows[intCount].Cells[0].Value = "TO";
                GrdAccount.Rows[intCount].Cells[1].Value = "A00403";
                GrdAccount.Rows[intCount].Cells[2].Value = "ROUND OFF";
                GrdAccount.Rows[intCount].Cells[3].Value = cboRoundOff.Text + txtRoundOff.Text;
                GrdAccount.Rows[intCount].Cells[4].Value = "0.00";
                intCount = intCount + 1;
            }

            if (TxtTaxAmt.Text == "") TxtTaxAmt.Text = "0";
            if (Convert.ToDouble(MissingQtyValueCal) > 0 || Convert.ToDouble(MissingQtyValueCal) < 0)
            {
                GrdAccount.Rows.Add();
                GrdAccount.Rows[intCount].Cells[0].Value = "TO";
                GrdAccount.Rows[intCount].Cells[1].Value = "A00179";
                GrdAccount.Rows[intCount].Cells[2].Value = "TN-VAT @14.5% ON SALES";
                
                GrdAccount.Rows[intCount].Cells[4].Value = Math.Abs(Convert.ToDouble(MissingQtyValueCal));
                GrdAccount.Rows[intCount].Cells[3].Value = "0.00";
                
                intCount = intCount + 1;
            }

            if (TxtMissingSpare.Text == "") TxtMissingSpare.Text = "0";
            if (Convert.ToDouble(TxtMissingSpare.Text) > 0 || Convert.ToDouble(TxtMissingSpare.Text) < 0)
            {
                GrdAccount.Rows.Add();
                GrdAccount.Rows[intCount].Cells[0].Value = "BY";
                GrdAccount.Rows[intCount].Cells[1].Value = "A01088";
                GrdAccount.Rows[intCount].Cells[2].Value = "SHORTAGE OF SPARES IN SALES RETURN";
                GrdAccount.Rows[intCount].Cells[4].Value = Math.Abs(Convert.ToDouble(TxtMissingSpare.Text));
                GrdAccount.Rows[intCount].Cells[3].Value = "0.00";
            }


            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();

        }

        private void GridDiscountDetails_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridDiscountDetails.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Discount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridDiscountDetails_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridDiscountDetails, 1, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GridDiscountDetails.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Discount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                        FrmV.Show(this);
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridDiscountDetails);

                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridDiscountDetails.Rows.Insert(GridDiscountDetails.CurrentRow.Index, DataGrid);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridDiscountDetails_Validated(object sender, EventArgs e)
        {
            DisCountAmountDetails();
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

        private void TbSR_SelectedIndexChanged(object sender, EventArgs e)
        {
            CallAccountDetails();
        }

        private void BtnSalePend_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                FillPendGrn();
                GrpPend.Visible = true;
                GrpPend.BringToFront();
            }
            else
            {
                MessageBox.Show("Location Code should not be empty");
            }
        }

        private void PicClose_Click(object sender, EventArgs e)
        {
            GrpPend.Visible = false;
            GrpPend.SendToBack();
        }

        private void FlxPendGrn_MouseClick(object sender, MouseEventArgs e)
        {
            if (FlxPendGrn.MouseRow > 0)
            {
                int CurrentRow = FlxPendGrn.Row;
                if (Convert.ToString(FlxPendGrn[CurrentRow, 1]) != "")
                {
                    if (FlxPendGrn.ColSel == 5)
                    {
                        DataTable dt = new DataTable();
                        TxtGrn.Text = Convert.ToString(FlxPendGrn[CurrentRow, 1]);
                        GridInvoice.Rows.Clear();
                        if (TxtGrn.Text != "")
                        {
                            DataTable DS = new DataTable();
                            DS = BL.SalesRetSelect("FillGrn", "", TxtGrn.Text, "");
                            int row = DS.Rows.Count;
                            if (row > 0)
                            {
                                for (int i = 0; i < row; i++)
                                {
                                    GridInvoice.Rows.Add();
                                    GridInvoice.Rows[i].Cells[0].Value = DS.Rows[i]["ItemCode"].ToString();
                                    GridInvoice.Rows[i].Cells[1].Value = DS.Rows[i]["ItemName"].ToString();
                                    GridInvoice.Rows[i].Cells[2].Value = DS.Rows[i]["Qty"].ToString();
                                    GridInvoice.Rows[i].Cells[3].Value = DS.Rows[i]["UOM"].ToString();
                                }
                            }
                        }
                        txtCustomerCode.Text = Convert.ToString(FlxPendGrn[CurrentRow, 3]);
                        txtCustomerName.Text = Convert.ToString(FlxPendGrn[CurrentRow, 4]);
                        ReadMainSerialNo(dt = BL.SalesRetSelect("FillMainSRSerialNo", TxtGrn.Text,"", ""));
                        ReadSerialNo(dt = BL.SalesRetSelect("FillSubSRSerialNo", TxtGrn.Text, "", ""));
                        PopUp.MissingItem = BL.SalesRetSelect("Fillshortage", TxtGrn.Text, TxtRetDate.Text, "");
                        if (PopUp.MissingItem.Rows.Count > 0)
                        {
                            BtnMissingQty.Enabled = true;
                        }
                        else
                        {
                            BtnMissingQty.Enabled = false;
                        }
                        GrpPend.Visible = false;
                        GrpPend.SendToBack();
                        Rowcount = 0;
                    }

                }
            }
        }

        private void TxtGrn_TextChanged(object sender, EventArgs e)
        {
        }

        private void TxtMissingSpare_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMissingSpare.Text, e);
        }

        private void BtnMissingQty_Click(object sender, EventArgs e)
        {
            for (int i = 0; i < PopUp.MissingItem.Rows.Count; i++)
            {
                if (Convert.ToString(PopUp.MissingItem.Rows[i]["Rate"]) == "")
                {
                    MessageBox.Show("Please update your price panel",SW.strCompanyName);
                    return;
                }
            }
            PopUp pop = new PopUp();
            pop.Data(PopUp.MissingItem, this, "SalesReturn",null);
            pop.ShowDialog();
        }

        private bool ChkInnerQtyLinq()
        {
            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                for (int i = 0; i < GridInvoice.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ItemCode"] = Convert.ToString(GridInvoice.Rows[i].Cells[0].Value);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GridInvoice.Rows[i].Cells[2].Value);
                    DTMain.Rows.Add(DRow1);
                }
                DataTable DS = new DataTable();
                DS = BL.SalesRetSelect("FillGrnCheck", "", TxtGrn.Text, "");

                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    var Results = from row in DTMain.AsEnumerable()
                                  where ((row.Field<string>("ItemCode") == DS.Rows[i]["ItemCode"].ToString()))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }

                    if (Found.Rows.Count > 0)
                    {
                        var newSort = from row in DTMain.AsEnumerable()
                                      where ((row.Field<string>("ItemCode") == DS.Rows[i]["ItemCode"].ToString()))
                                      group row by new { ItemCode = row.Field<string>("ItemCode") } into grp
                                      select new
                                      {
                                          ItemCode = grp.Key.ItemCode,
                                          ReceivedQty = grp.Sum(r => r.Field<double>("ReceivedQty"))
                                      };


                        DataTable dt = new DataTable();
                        dt.Columns.Add("ItemCode", typeof(string));
                        dt.Columns.Add("ReceivedQty", typeof(double));

                        foreach (var item in newSort)
                        {
                            dt.Rows.Add(item.ItemCode, item.ReceivedQty);
                        }

                        if (Convert.ToDouble(DS.Rows[i]["ReceivedQty"]) != Convert.ToDouble(dt.Rows[0]["ReceivedQty"]))
                        {
                            MessageBox.Show("Qty is Mismatched for this item " + DS.Rows[i]["ItemCode"].ToString() , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            ChkQty = false;
                            return false;
                        }
                    }
                    else
                    {
                        MessageBox.Show(DS.Rows[i]["ItemCode"].ToString()+ " Item should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkQty = false;
                        return false;
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Please,Contact Your Administrator");
            }

            return ChkQty;
        }

        private void txtRoundOff_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(txtRoundOff.Text, e);
        }

        private void txtRoundOff_Validated(object sender, EventArgs e)
        {
            SubTotal();
            TaxTotal();
            DisCountAmountDetails();
        }

        private void TxtInvoiceNo_DoubleClick_1(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
            {
                Callsearch("InvoiceNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter && TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InvoiceNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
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

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && TxtLocationCode.Text != "")
                {
                    Callsearch("InvoiceNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void txtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
            {
                Callsearch("CustomerCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                FrmV.ShowDialog(this);
            }
        }

        private void txtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter && TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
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

        private void txtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && TxtLocationCode.Text != "")
                {
                    Callsearch("CustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesReturnGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

    }
}

