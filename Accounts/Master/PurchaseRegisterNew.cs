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
    public partial class PurchaseRegisterNew : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public PurchaseRegisterNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        
        private void InvoiceReport_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdInvC);
           //GrdInvC.RowCount = 2;
           CmbRptType.Text = "Summary";
           TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd a,Tbl_Location  b where a.LocationCode =b.LocationCode and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b ,tbl_invoicedt c where a.CustomerCode=b.CustomerCode and a.InvoiceNo=c.InvoiceNo and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "' and  Productcode='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b ,tbl_invoicedt c where a.CustomerCode=b.CustomerCode and a.InvoiceNo=c.InvoiceNo  and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "' and a.invoiceno='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b ,tbl_invoicedt c where a.CustomerCode=b.CustomerCode and a.InvoiceNo=c.InvoiceNo and Productcode='" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "Invoice":
                      
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd a,tbl_invoicedt b where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and LocationCode= '" + TxtLocationCode.Text + "' and ProductCode= '" + TxtProdCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd where InvoiceType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd a, Tbl_invoiceDt b where a.invoiceno =b.invoiceno and InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and ProductCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        break;

                    case "Product":
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and InvoiceType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "'and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and  InvoiceType='" + CmbInvType.Text + "' and a.invoiceNo= '" + TxtInvoiceNo.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and CustomerCode= '" + TxtCustCode.Text + "' and a.InvoiceNo= '" + TxtInvoiceNo.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and LocationCode= '" + TxtLocationCode.Text + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        }
                        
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
                        TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        CmbInvType.Text = "Taxable";
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "Product":
                        TxtProdCode.Text = FrmView.listvar;
                        TxtProdName.Text = FrmView.ListSubVar;
                        break;

                    case "Invoice":
                        TxtInvoiceNo.Text = FrmView.listvar;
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                FrmV.Show(this);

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
            SW.SWCntrlsClear(this);
            GrdInvC.Cols = 14;
            GrdInvC.Rows = 1;
            TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbRptType.Text = "Summary";
        }
        public void LoadReport()
        {
            try
            {
                GrdInvC.DataSource = null;
                GrdInvC.Cols = 39;
                GrdInvC.Rows = 3;
                GrdInvC.FixedRows = 3;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = Bl.PurchaseRegisterNew(MdlAuto.StrLoginEmployeeCode, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), TxtProdCode.Text, "Summary");
              //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");

                 if (dt.Rows.Count > 0)
                {
                    GrdInvC.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInvC.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //GrdInvC.Tree.Style = TreeStyleFlags.CompleteLeaf;
                   // GrdInvC.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInvC.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInvC.AllowDragging = AllowDraggingEnum.Both;
                    GrdInvC.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdInvC.Cols - 1, SW.strCompanyName + SW.AccountYear().ToString() + "");
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdInvC.Cols - 1, "Purchase Register Between : " + Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy"));
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdInvC.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, GrdInvC.Cols - 1, true);

                    GrdInvC[2, 0] = "SL No";
                    GrdInvC[2, 1] = "Location Code";
                    GrdInvC[2, 2] = "Location Name";
                    GrdInvC[2, 3] = "Invoice Type";
                    GrdInvC[2, 4] = "Bill Type";
                    GrdInvC[2, 5] = "Voucher No";
                    GrdInvC[2, 6] = "Voucher Date";
                           
                    GrdInvC[2, 7] = "Invoice No";
                    GrdInvC[2, 8] = "Invoice Date";
                    GrdInvC[2, 9] = "Party Code";
                    GrdInvC[2, 10] = "Party Name";
                    GrdInvC[2, 11] = "Party Address";
                    GrdInvC[2, 12] = "TinNo";
                    GrdInvC[2, 13] = "CstNo";
                    GrdInvC[2, 14] = "EccNo";
                    GrdInvC[2, 15] = "Qty";
                            
                    GrdInvC[2, 16] = "Product Total";
                    GrdInvC[2, 17] = "Labour Charges";
                    GrdInvC[2, 18] = "Assessable Value";
                    GrdInvC[2, 19] = "Packing Forward Charges";
                    GrdInvC[2, 20] = "Rate of Excise Duty";
                    GrdInvC[2, 21] = "Excise Duty";
                    GrdInvC[2, 22] = "Edu.Cess @2%";
                    GrdInvC[2, 23] = "H. Edu.Cess @1%";
                    GrdInvC[2, 24] = "CVD Amount";
                    GrdInvC[2, 25] = "CVD Cess Amount";
                    GrdInvC[2, 26] = "CVD SHCess Amount";
                    GrdInvC[2, 27] = "Custom Duty Amount";
                    GrdInvC[2, 28] = "Custom Duty Cess Amount";
                    GrdInvC[2, 29] = "Custom Duty SHCess Amount";
                    GrdInvC[2, 30] = "Additional Duty";
                    GrdInvC[2, 31] = "Rate of Sales Tax";
                    GrdInvC[2, 32] = "VAT";
                    GrdInvC[2, 33] = "CST";
                    GrdInvC[2, 34] = "Freight";
                    GrdInvC[2, 35] = "Others";
                    GrdInvC[2, 36] = "Net Total";
                    GrdInvC[2, 37] = "RoundOff Value";
                    GrdInvC[2, 38] = "Round Amount";
             

                    //GrdInvC.OutlineCol = 0;
                    //GrdInvC.set_ColWidth(0, 250);
                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInvC.Rows = GrdInvC.Rows + 1;
                        //GrdInvC.set_IsSubtotal(GrdInvC.Rows - 1, true);
                        //GrdInvC.set_RowOutlineLevel(GrdInvC.Rows - 1, 0);
                        GrdInvC[GrdInvC.Rows - 1, 0] = (i + 1).ToString();
                        GrdInvC[GrdInvC.Rows - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 2] = dt.Rows[i]["LocationName"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 3] = dt.Rows[i]["InvoiceType"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 4] = dt.Rows[i]["PurchaseBillType"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 5] = dt.Rows[i]["VoucherNo"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 6] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdInvC[GrdInvC.Rows - 1, 7] = dt.Rows[i]["InvoiceNo"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 8] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInvC[GrdInvC.Rows - 1, 9] = dt.Rows[i]["PartyCode"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 10] = dt.Rows[i]["PartyName"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 11] = dt.Rows[i]["Address"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 12] = dt.Rows[i]["TinNo"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 13] = dt.Rows[i]["CstNo"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 14] = dt.Rows[i]["EccNo"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 15] = dt.Rows[i]["Qty"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 16] = dt.Rows[i]["ProductTotal"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 17] = dt.Rows[i]["LabourCharges"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 18] = dt.Rows[i]["AssValue"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 19] = dt.Rows[i]["PackingForwardingAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 20] = dt.Rows[i]["EDPer"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 21] = dt.Rows[i]["EDAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 22] = dt.Rows[i]["CessAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 23] = dt.Rows[i]["ShCessAmount"].ToString();

                        GrdInvC[GrdInvC.Rows - 1, 24] = dt.Rows[i]["CVDAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 25] = dt.Rows[i]["CVDCessAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 26] = dt.Rows[i]["CVDShCessAmount"].ToString();

                        GrdInvC[GrdInvC.Rows - 1, 27] = dt.Rows[i]["CusDutyAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 28] = dt.Rows[i]["CusCessAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 29] = dt.Rows[i]["CusShCessAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 30] = dt.Rows[i]["AdditionalDuty"].ToString();

                        GrdInvC[GrdInvC.Rows - 1, 31] = dt.Rows[i]["RateOfTax"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 32] = dt.Rows[i]["VATAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 33] = dt.Rows[i]["CSTAmount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 34] = dt.Rows[i]["Freight"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 35] = dt.Rows[i]["Others"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 36] = dt.Rows[i]["TotalAmount"].ToString();
                        if (Convert.ToString(dt.Rows[i]["RoundOffType"]) != "")
                        {
                            GrdInvC[GrdInvC.Rows - 1, 37] = Convert.ToDouble(dt.Rows[i]["RoundOffType"].ToString() + dt.Rows[i]["RoundValue"].ToString());
                        }
                        else
                        {
                            GrdInvC[GrdInvC.Rows - 1, 37] = 0;
                        }
                        GrdInvC[GrdInvC.Rows - 1, 38] = dt.Rows[i]["RoundAmount"].ToString();
                        GrdInvC.set_MergeRow(0, true);
                        GrdInvC.set_MergeRow(1, true);
                    }

                    GrdInvC.AutoSizeCols();
                    GrdInvC.AutoSizeCol(3, 15);
                    SW.SWRowHeaderNoComp(GrdInvC);


                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadDetailedSummary()
        {
            try
            {
                GrdInvC.DataSource = null;
                GrdInvC.Cols = 18;
                GrdInvC.Rows = 3;
                GrdInvC.FixedRows = 3;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = Bl.PurchaseRegisterNew(MdlAuto.StrLoginEmployeeCode, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), TxtProdCode.Text, "DetailedSummary");
                if (dt.Rows.Count > 0)
                {
                    GrdInvC.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInvC.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInvC.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInvC.AllowDragging = AllowDraggingEnum.Both;
                    GrdInvC.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdInvC.Cols - 1, SW.strCompanyName + SW.AccountYear().ToString() + "");
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdInvC.Cols - 1, "Purchase Register Between : " + Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy"));
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdInvC.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInvC.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, GrdInvC.Cols - 1, true);

                    GrdInvC[2, 0] = "SL No";
                    GrdInvC[2, 1] = "Purchase BillType";
                    GrdInvC[2, 2] = "Location Code";
                    GrdInvC[2, 3] = "Location Name";
                    GrdInvC[2, 4] = "Voucher No";
                    GrdInvC[2, 5] = "Voucher Date";
                    GrdInvC[2, 6] = "Party Code";
                    GrdInvC[2, 7] = "Party Name";
                    GrdInvC[2, 8] = "Po No";
                    GrdInvC[2, 9] = "Po Date";
                    GrdInvC[2, 10] = "Material Code";
                    GrdInvC[2, 11] = "Material Name";
                    GrdInvC[2, 12] = "Po Rate";
                    GrdInvC[2, 13] = "Received Qty";
                    GrdInvC[2, 14] = "Rate";
                    GrdInvC[2, 15] = "Amount";
                    GrdInvC[2, 16] = "Service Rate";
                    GrdInvC[2, 17] = "Service Amount";
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInvC.Rows = GrdInvC.Rows + 1;
                        GrdInvC[GrdInvC.Rows - 1, 0] = (i + 1).ToString();
                        GrdInvC[GrdInvC.Rows - 1, 1] = dt.Rows[i]["InvoiceType"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 2] = dt.Rows[i]["LocationCode"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 3] = dt.Rows[i]["LocationName"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 4] = dt.Rows[i]["VoucherNo"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 5] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdInvC[GrdInvC.Rows - 1, 6] = dt.Rows[i]["PartyCode"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 7] = dt.Rows[i]["PartyName"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 8] = dt.Rows[i]["PoNo"].ToString();
                        if ((dt.Rows[i]["PoDate"]).ToString()!="")
                        {
                            GrdInvC[GrdInvC.Rows - 1, 9] = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdInvC[GrdInvC.Rows - 1, 9] = "";
                        }
                        GrdInvC[GrdInvC.Rows - 1, 10] = dt.Rows[i]["MaterialCode"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 11] = dt.Rows[i]["materialname"].ToString();
                        if (dt.Rows[i]["Porate"] != null)
                        {
                            GrdInvC[GrdInvC.Rows - 1, 12] = dt.Rows[i]["Porate"].ToString();
                        }
                        else
                        {
                            GrdInvC[GrdInvC.Rows - 1, 12] = "0.00";
                        }
                        GrdInvC[GrdInvC.Rows - 1, 13] = dt.Rows[i]["ReceivedQty"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 14] = dt.Rows[i]["Rate"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 15] = dt.Rows[i]["Amount"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 16] = dt.Rows[i]["serviceRate"].ToString();
                        GrdInvC[GrdInvC.Rows - 1, 17] = dt.Rows[i]["serviceAmount"].ToString();
                        GrdInvC.set_MergeRow(0, true);
                        GrdInvC.set_MergeRow(1, true);
                    }

                    GrdInvC.AutoSizeCols();
                    SW.SWRowHeaderNoComp(GrdInvC);



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void loadGstRegister()
        {
            DataTable DTT = new DataTable();
            DTT = dt = Bl.PurchaseRegisterNew(MdlAuto.StrLoginEmployeeCode, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), TxtProdCode.Text, "GetGST");
            if (DTT.Rows.Count > 0)
            {
                GrdInvC.DataSource = DTT;
            }
            else
            {
                MessageBox.Show("No Data Found");
            }
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbRptType.Text != "")
                {
                    if (CmbRptType.Text == "Summary")
                    {
                        if (ChkGST.Checked == true)
                        {
                            loadGstRegister();
                        }
                        else
                        {
                            LoadReport();
                        }

                    }
                    else if (CmbRptType.Text == "Detailed")
                    {
                        LoadDetailedSummary();
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Report Type",SW.strCompanyName);
                    return;
                }

              
               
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
                MessageBox.Show("Date Should be with The current Accounting year",SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker2.Text)> SW.SWDateNow())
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if(TxtLocationCode.Text !="")
                    {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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


        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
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

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInvC.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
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

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdInvC.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdInvC.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog | PrintGridFlags.FitToPageWidth);
        }

        private void ChkGST_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkGST.Checked == true)
            {
                TxtFrom.Text = "01/07/2017";
            }
            else
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
        }
    }
}
