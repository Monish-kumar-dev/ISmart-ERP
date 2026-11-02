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
    public partial class CenvatRegister : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public CenvatRegister()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        
        private void InvoiceReport_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdInv);
           //GrdInv.RowCount = 2;

           TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           CmbInvType.Text = "Inputs Goods";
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
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;
            TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbInvType.Text = "Inputs Goods";
        }
        public void LoadReport()
        {
            try
            {
                GrdInv.Cols = 20;
                GrdInv.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = Bl.CenvatRegister(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), TxtProdCode.Text, "FirstLevel");
              //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");

                 if (dt.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "SL No";
                    GrdInv[0, 1] = "Location Code";
                    GrdInv[0, 2] = "Location Name";
                    GrdInv[0, 3] = "Invoice Type";
                    GrdInv[0, 4] = "Document No";
                    GrdInv[0, 5] = "Document Date";
                    GrdInv[0, 6] = "Supplier Code";
                    GrdInv[0, 7] = "Supplier Name";
                    GrdInv[0, 8] = "Supplier Type";
                    GrdInv[0, 9] = "Supplier ECC No.";
                    GrdInv[0, 10] = "Date ";
                    GrdInv[0, 11] = "Assable Value";
                    GrdInv[0, 12] = "Rate of Excise Duty";
                    GrdInv[0, 13] = "Excise Duty";
                    GrdInv[0, 14] = "Edu.Cess @2%";
                    GrdInv[0, 15] = "H. Edu.Cess @1%";
                    GrdInv[0, 16] = "Item Code";
                    GrdInv[0, 17] = "Description";
                    GrdInv[0, 18] = "Sub Head";
                    GrdInv[0, 19] = "Qty receveid";
                 
             

                    //GrdInv.OutlineCol = 0;
                    //GrdInv.set_ColWidth(0, 250);
                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        //GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        //GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = (i + 1).ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dt.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dt.Rows[i]["DocumentType"].ToString();
                        if (dt.Rows[i]["InvoiceNo"].ToString() != "")
                        {
                            GrdInv[GrdInv.Rows - 1, 4] = dt.Rows[i]["InvoiceNo"].ToString();
                        }
                        if (dt.Rows[i]["InvoiceDate"].ToString() != "")
                        {
                            GrdInv[GrdInv.Rows - 1, 5] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdInv[GrdInv.Rows - 1, 6] = dt.Rows[i]["PartyCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dt.Rows[i]["PartyName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dt.Rows[i]["SupplierType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dt.Rows[i]["EccNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 11] = dt.Rows[i]["AssValue"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 12] = dt.Rows[i]["EDPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dt.Rows[i]["EdAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dt.Rows[i]["CessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dt.Rows[i]["ShCessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dt.Rows[i]["MaterialCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dt.Rows[i]["MaterialName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dt.Rows[i]["SubHeadNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dt.Rows[i]["ReceivedQty"].ToString();
                        GrdInv.set_ColHidden(12, true);
                        GrdInv.set_ColHidden(16, true);
                        GrdInv.AutoSizeCols();

                        GrdInv.Subtotal(AggregateEnum.Clear);
                        GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 11);
                        GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 13);
                        GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 14);
                        GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 15);
                        GrdInv.Subtotal(AggregateEnum.Sum,0,-1,19);
                        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    

                        //GrdInv.Subtotal(
                        //GrdInv.get_IsSubtotal(11);
                        //GrdInv.get_IsSubtotal(13);
                        //GrdInv.get_IsSubtotal(14);
                        //GrdInv.get_IsSubtotal(15);
                        //GrdInv.get_IsSubtotal(19);
                        //Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");

                        //if (dtL1.Rows.Count > 0)
                        //{
                        //    for (int k = 0; k < dtL1.Rows.Count; k++)
                        //    {
                       
                        //        if (dt.Rows[i]["InvoiceNo"].ToString() == dtL1.Rows[k]["InvoiceNo"].ToString())
                        //        {
                        //            GrdInv.Rows = GrdInv.Rows + 1;
                        //            //if(k == 0)
                        //            //{
                        //            //    GrdInv[GrdInv.Rows + 1, 2] = "ItemCode";
                        //            //    GrdInv[GrdInv.Rows + 1, 3] = "Item Name";
                        //            //    GrdInv[GrdInv.Rows + 1, 4] = "Quantity";
                        //            //    GrdInv[GrdInv.Rows + 1, 5] = "Uom";
                        //            //    GrdInv[GrdInv.Rows + 1, 6] = "Rate";
                        //            //    GrdInv[GrdInv.Rows + 1, 7] = "TotalAmount";
                        //            //    GrdInv.Rows = GrdInv.Rows + 1;
                        //            //}
                        //            GrdInv.set_IsSubtotal(GrdInv.Rows - 1, false);
                        //            GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[k]["ProductCode"].ToString();
                        //            GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[k]["ProductName"].ToString();
                        //            GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[k]["Qty"].ToString();
                        //            GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[k]["Uom"].ToString();
                        //            GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[k]["Rate"].ToString();
                        //            GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[k]["Amount"].ToString();
                        //            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, true);
                        //            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.DarkBlue);
                        //            //GrdInv.set_IsCollapsed(GrdInv.Rows - 1, true);
                        //        }
                        //    }

                        //}
                        //j++;
                    }
                    //for (int i = 0; i < GrdInv.Cols; i++)
                    //{
                    //    if (i != 3)
                    //    {
                    //        licolwidth = licolwidth + GrdInv.get_ColWidth(i);
                    //    }
                    //}

                    //GrdInv.set_ColWidth(3, (GrdInv.Width - licolwidth) - 25);

                    //for (int i = 1; i < GrdInv.Rows - 1; i++)
                    //{
                    //    if (GrdInv.get_IsSubtotal(i) != true)
                    //    {
                    //        GrdInv.set_IsCollapsed(i, true);
                    //    }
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
               

                GrdInv.AutoSizeCol(1, 50);
                GrdInv.AutoSizeCol(3, 15);
                SW.SWRowHeaderNoComp(_flex);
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
    }
}
