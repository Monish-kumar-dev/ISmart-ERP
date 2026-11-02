using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class CustReceiptRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public CustReceiptRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void InvoiceReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdInv);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            CmbType.SelectedIndex = 0;
            //lblsaretno.Visible = false;
           
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //GrdInv.RowCount = 2;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd1 a,Tbl_Location  b where a.LocationCode=b.LocationCode and a.accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case  "InvoiceTo":
                                  if (TxtCustCode.Text == "")
                        {
                            //  string string1 = "select distinct  substring(b.invoiceno,11,5) as InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                            string string1 = "select distinct  InvoiceNo from ViwInvoiceAutoNewRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' ";
                            SW.SWComSearch(string1, "InvoiceTo", "InvoiceNo", "", this, "where", "Invoice No", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string string1 = "select distinct  InvoiceNo from ViwInvoiceAutoNewRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'and  customercode= '" + TxtCustCode.Text + "'";
                            SW.SWComSearch(string1, "InvoiceTo", "InvoiceNo", "", this, "where", "Invoice No", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case"InvoiceFrom":
                             if (TxtCustCode.Text == "")
                        {
                            //  string string1 = "select distinct  substring(b.invoiceno,11,5) as InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                            string string1 = "select distinct  InvoiceNo from ViwInvoiceAutoNewRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'";
                            SW.SWComSearch(string1, "InvoiceFrom", "InvoiceNo", "", this, "where", "Invoice No", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string string1 = "select distinct  InvoiceNo from ViwInvoiceAutoNewRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'and  customercode= '" + TxtCustCode.Text + "'";
                            SW.SWComSearch(string1, "InvoiceFrom", "InvoiceNo", "", this, "where", "Invoice No", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                  
                    case "Invoice":

                        if (TxtCustCode.Text == "")
                        {
                            //  string string1 = "select distinct  substring(b.invoiceno,11,5) as InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                            string string1 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceAutoNewRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'";
                            SW.SWComSearch(string1, "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string string1 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceAutoNewRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'and  customercode= '" + TxtCustCode.Text + "'";
                            SW.SWComSearch(string1, "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Customer":

                        //  string string1 = "select distinct  substring(b.invoiceno,11,5) as InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                        string string4 = "select distinct  a.CustomerCode,b.customername from TBL_INVOICEHD1 as a,tbl_customerht as b   where  a.customercode=b.customercode and  a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "'";
                        SW.SWComSearch(string4, "Customer", "a.CustomerCode", "b.customername", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
 
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;
                        
                 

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
                    if (CmbTally.Checked == false)
                    {
                        //if (CmbInvType.Text == "")
                        //{
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                        //}
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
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
                if (CmbTally.Checked == false)
                {
                    //if (CmbInvType.Text == "")
                    //{
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                    //}
                }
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
                //if (CmbInvType.Text != "")
                //{
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                //}
                //else
                //{
                //    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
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
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
           // SW.SWCntrlsClear(this);
            GrdInv.DataSource = null;
           
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;

            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtContractType.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtCatCode.Clear();
            TxtCatName.Clear();
            TxtSalesType.Clear();
 
            TxtSalesType.Text = "";
            TxtContractType.Text = "";
            TxtCatCode.Text = "";
            TxtCatName.Text = "";
        


            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            //lblsaretno.Visible = false;
         
            CmbTally.Checked = false;
            if (CmbTally.Checked == false)
            {
                TxtProdCode.Visible = true;
                TxtProdName.Visible = true;
                label5.Visible = true;
            }
            else
            {
                TxtProdCode.Visible = false;
                TxtProdName.Visible = false;
                label5.Visible = false;
            }
        }

        public void LoadReport1()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 32;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, "", TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed",TxtCatCode.Text,TxtSalesType.Text,TxtContractType.Text,"","","");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Voucher No";
                    GrdInv[0, 1] = "Voucher Date";
                    GrdInv[0, 2] = "Voucher Type";
                    GrdInv[0, 3] = "Party Name";
                    GrdInv[0, 4] = "Category";
                    GrdInv[0, 5] = "Item Code";
                    GrdInv[0, 6] = "PO No";
                    GrdInv[0, 7] = "Po Date";
                    GrdInv[0, 8] = "Customer OrderNo";
                    GrdInv[0, 9] = "Customer PartNo";
                    GrdInv[0, 10] = "Item Name";
                    GrdInv[0, 11] = "Qty";
                    GrdInv[0, 12] = "Basic Rate";
                    GrdInv[0, 13] = "Amortisation Rate";
                    GrdInv[0, 14] = "Sales Amount";
                    GrdInv[0, 15] = "Amortisation Amount";
                    GrdInv[0, 16] = "Packing Rate";
                    GrdInv[0, 17] = "Packing";
                   // GrdInv[0, 18] = "Cenvat";
                    GrdInv[0, 18] = "Tax";
                    GrdInv[0, 19] = "CGSTPer";
                    GrdInv[0, 20] = "CGSTAmount";
                    GrdInv[0, 21] = "SGSTPer";
                    GrdInv[0, 22] = "SGSTAmount";
                    GrdInv[0, 23] = "IGSTPer";
                    GrdInv[0, 24] = "IGSTAmount";
                    GrdInv[0, 25] = "UTGSTPer";
                    GrdInv[0, 26] = "UTGSTAmount";
                    //GrdInv[0, 12] = "SH Cess";
                    GrdInv[0, 27] = "Freight Rate";
                    //////GrdInv[0, 14] = "VAT 14.5%";
                    //////GrdInv[0, 15] = "CST 1%";
                    //////GrdInv[0, 16] = "CST 2%";
                    GrdInv[0, 28] = "Freight Amount";
                    GrdInv[0, 29] = "TCS Amount";
                    GrdInv[0, 30] = "TotalAmount";
                      GrdInv[0, 31] = "Remarks";
                
                  

                  
                    //GrdInv[0, 27] = "CGSTPer";
                    //GrdInv[0, 28] = "CGSTAmount";
                    //GrdInv[0, 29] = "SGSTPer";

                    //GrdInv[0, 30] = "SGSTAmount";
                    //GrdInv[0, 31] = "IGSTPer";
                    //GrdInv[0, 32] = "IGSTAmount";
                    //GrdInv[0, 33] = "UTGSTPer";
                    //GrdInv[0, 34] = "UTGSTAmount";
                    //GrdInv[0, 35] = "Total Amount";
                    //GrdInv[0, 36] = "Remarks";

                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 150);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 100);
                    GrdInv.set_ColWidth(8, 100);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100);
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 150);
                    GrdInv.set_ColWidth(14, 100);
                    GrdInv.set_ColWidth(15, 150);
                    GrdInv.set_ColWidth(16, 100);
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                    GrdInv.set_ColWidth(21, 100);
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 100);
                    GrdInv.set_ColWidth(26, 100);
                    GrdInv.set_ColWidth(27, 200);
                    GrdInv.set_ColWidth(28, 200);

                    GrdInv.set_ColWidth(29, 200);
                    GrdInv.set_ColWidth(30, 200);

                    GrdInv.set_ColWidth(31, 200);
                  
                  
                    
                  
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["SubGroupName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PONo"].ToString();
                        if (Convert.ToString(dtM.Rows[i]["PODate"]) == "")
                        {
                            GrdInv[GrdInv.Rows - 1, 7] = "";
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDateTime(dtM.Rows[i]["PODate"]).ToString("dd/MM/yyyy");
                        }
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["CustomerPONo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["PartName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Qty"];
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["BasicRate"];
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["AmorRate"];
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["Amount"];
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["AmorAmount"];
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["PackPer"];
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["PackAmt"];
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["TaxType"];

                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["EDPer"];
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["EDAmt"];

                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["TaxPer"];
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["TaxAmt"];


                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["SerTaxPer"];
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["SerTaxAmt"];

                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["SBcessPer"];
                        GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["SBcessAmount"];
                        GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["Forwardingper"];
                        GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["ForwardingAmt"];

                        GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtM.Rows[i]["TCS"]).ToString("N2");

                        //GrdInv[0, 27] = dtM.Rows[i]["SerTaxAmt"];
                        ////GrdInv[0, 14] = "VAT 14.5%";
                        ////GrdInv[0, 15] = "CST 1%";
                        ////GrdInv[0, 16] = "CST 2%";
                        //GrdInv[0, 28] = dtM.Rows[i]["SerTaxAmt"];
                            
                            
                        GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["TotalAmount"];
                        GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["Remarks"].ToString();
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 11; c < 31; c++)
                    {
                        GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void TallyLoadReport()
        {
            try
            { 
                GrdInv.Rows = 1;
                GrdInv.Cols = 17;

                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, "", TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport",TxtCatCode.Text,TxtSalesType.Text,TxtContractType.Text,"","","");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "VOUCHER NO";
                    GrdInv[0, 1] = "VOUCHER DATE";
                    GrdInv[0, 2] = "VOUCHER TYPE";
                    GrdInv[0, 3] = "PARTY NAME";
                    GrdInv[0, 4] = "CATEGORY";
                    GrdInv[0, 5] = "SALES AMOUNT";
                    GrdInv[0, 6] = "PACKING";
                    GrdInv[0, 7] = "CENVAT";
                    GrdInv[0, 8] = "EDUCATIONAL CESS";
                    GrdInv[0, 9] = "SH CESS";
                    GrdInv[0, 10] = "VAT5%";
                    GrdInv[0, 11] = "VAT14.5%";
                    GrdInv[0, 12] = "TCS1%";
                    GrdInv[0, 13] = "CST2%";
                    GrdInv[0, 14] = "FREIGHT AMOUNT";
                    GrdInv[0, 15] = "NARRATION";
                    GrdInv[0, 16] = "TOTAL AMOUNT";

                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 150);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 100);
                    GrdInv.set_ColWidth(7, 100);
                    GrdInv.set_ColWidth(8, 100);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100);
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 120);
                    GrdInv.set_ColWidth(15, 100);
                    GrdInv.set_ColWidth(16, 100);

                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd-MM-yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["Category"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["SalesAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["Packing"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["Cenvat"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = "0.00";
                        GrdInv[GrdInv.Rows - 1, 9] = "0.00";
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["Vat5"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Vat145"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["TCS"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["CST2"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["FreightAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = "";
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["TotalAmount"].ToString();
                        j++;
                    }
                    //GrdInv.Subtotal(AggregateEnum.Clear);
                    //for (int c = 5; c <= 16; c++)
                    //{
                    //    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        
        private void BtnProcess_Click(object sender, EventArgs e)
 
        {
            try
            {
               
              
                

                
 
                LoadReport();
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
       
        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LoadReport()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 23;
                //GrdInv.FixedRows = 1;
                //GrdInv.FixedCols = 23;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceAutoRptNew(TxtLocationCode.Text, TxtCustCode.Text,"", TxtFrom.Text, TxtTo.Text, "CustReceiptDetailed","","");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                    //GrdInv.DataSource = dtM;

   
                    GrdInv[0, 0] = "INVOICE NO";
                    GrdInv[0, 1] = "INVOICE DATE";
                    GrdInv[0, 2] = "DOCNO";
                    GrdInv[0, 3] = "DOCTYPE";
                    GrdInv[0, 4] = "INVOICEAMOUNT";
                    GrdInv[0, 5] = "DEBITAMOUNT";
                    GrdInv[0, 6] = "CREDITAMOUNT";
                    GrdInv[0, 7] = "REMARKS";
                    
  
                    GrdInv.set_RowHeight(0, 70);

             




                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["INVOICENO"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["INVOICEDATE"]).ToString("dd.MM.yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["DOCNO"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["DOCTYPE"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["INVOICEAMOUNT"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["DEBITAMOUNT"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["CREDITAMOUNT"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["REMARKS"].ToString(); 

                    }
              
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 4; c < 8; c++)
                    {
                        GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
       
       
        

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InvoiceReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                   
                    this.Hide();
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InvoiceReport_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CmbInvType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbInvType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            
            CmbInvType.SelectedIndex = -1;
            CmbPrint.SelectedIndex = 0;
            GrdInv.Rows = 1;
        }

        private void CmbInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

            if (CmbInvType.Text == "Export Invoice")
            {
                label5.Visible = false;
                TxtProdCode.Visible = false;
                TxtProdName.Visible = false;
                label8.Visible=false;
                    TxtCatCode.Visible=false;
                    TxtCatName.Visible=false;

                        label9.Visible=false;
                        TxtSalesType.Visible=false;
                        label10.Visible = false;
                            TxtContractType.Visible=false;
            }
            else
            {
                label5.Visible = true;
                TxtProdCode.Visible = true;
                TxtProdName.Visible = true;
                label8.Visible = true;
                TxtCatCode.Visible = true;
                TxtCatName.Visible = true;

                label9.Visible = true;
                TxtSalesType.Visible = true;
                label10.Visible = true;
                TxtContractType.Visible = true;
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdInv.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdInv.PrintGrid("Invoice",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void CmbTally_CheckedChanged(object sender, EventArgs e)
        {
            if (CmbTally.Checked == false)
            {
               
                TxtProdCode.Visible = true;
                TxtProdName.Visible = true;
                label5.Visible = true;
                CmbInvType.SelectedIndex = -1;
                GrdInv.Rows = 1;
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtContractType.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                TxtProdCode.Clear();
                TxtProdName.Clear();
                TxtCatCode.Clear();
                TxtCatName.Clear();
                TxtSalesType.Clear();
               
                TxtSalesType.Text = "";
                TxtContractType.Text = "";
                TxtCatCode.Text = "";
                TxtCatName.Text = "";
            }
            else
            {
               
                TxtProdCode.Visible = false;
                TxtProdName.Visible = false;
                label5.Visible = false;
                TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                GrdInv.Rows = 1;
                CmbInvType.SelectedIndex = -1;
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtContractType.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                TxtProdCode.Clear();
                TxtProdName.Clear();
                TxtCatCode.Clear();
                TxtCatName.Clear();
                TxtSalesType.Clear();
                
                TxtSalesType.Text = "";
                TxtContractType.Text = "";
                TxtCatCode.Text = "";
                TxtCatName.Text = "";
            }
        }

        private void TxtCatCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCatCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCatCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSalesType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("SalesType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSalesType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SalesType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSalesType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("SalesType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtContractType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ContractType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtContractType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ContractType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtContractType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ContractType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustReceiptRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInv_Click(object sender, EventArgs e)
        {

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTo);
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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

        

     
     
        


     

       
    }
}
