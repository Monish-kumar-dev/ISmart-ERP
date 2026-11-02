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
    public partial class InvoiceReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public InvoiceReport()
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
           lblsaretno.Visible = false;
           label3.Visible = true;
           //GrdInv.RowCount = 2;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                       
                    case "Location":
                        if (CmbInvType.Text != "Sales Return")
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd a,Tbl_Location  b, UserLocation c where a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "' and a.LocationCode =b.LocationCode and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_SalesReturnHd a,Tbl_Location  b, UserLocation c where a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "' and a.LocationCode =b.LocationCode and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Customer":

                         if (CmbInvType.Text != "Sales Return")
                        {
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct CustomerCode,CustomerName  from InvoiceDetails a where  a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct CustomerCode,CustomerName  from InvoiceDetails a ,tbl_invoicedt c where  a.InvoiceNo=c.InvoiceNo and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "' and  Productcode='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and a.InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct CustomerCode,CustomerName  from InvoiceDetails a ,tbl_invoicedt c where  a.InvoiceNo=c.InvoiceNo  and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "' and a.invoiceno='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and a.InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct CustomerCode,CustomerName  from InvoiceDetails a ,tbl_invoicedt c where  a.InvoiceNo=c.InvoiceNo and Productcode='" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        }
                        else
                        {
                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b  where a.CustomerCode=b.CustomerCode  and  a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "' ", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "' and c.ItemCode='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b  where a.CustomerCode=b.CustomerCode  and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.SalesReturnNo='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode='" + TxtProdCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                        }
                        break;

                    case "Invoice":

                        if (CmbInvType.Text != "Sales Return")
                        {
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd a,tbl_invoicedt b where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and LocationCode= '" + TxtLocationCode.Text + "' and ProductCode= '" + TxtProdCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd where InvoiceType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd a, Tbl_invoiceDt b where a.invoiceno =b.invoiceno and InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and ProductCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct  a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a.CustomerCode= '" + TxtCustCode.Text + "' and  a.LocationCode= '" + TxtLocationCode.Text + "' and c.ItemCode= '" + TxtProdCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a. accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "a.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a. LocationCode= '" + TxtLocationCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "a.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturnDate", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct  a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a.CustomerCode= '" + TxtCustCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "a.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct  a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and c.ItemCode= '" + TxtProdCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        break;

                    case "Product":

                        if (CmbInvType.Text != "Sales Return")
                        {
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
                        }
                        else
                        {
                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct  c.ItemCode,d.ItemName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct  c.ItemCode,d.ItemName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and a. CustomerCode= '" + TxtCustCode.Text + "'and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct c.ItemCode,d.ItemName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and a.SalesReturnNo= '" + TxtInvoiceNo.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct c.ItemCode,d.ItemName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.CustomerCode= '" + TxtCustCode.Text + "' and a.SalesReturnNo= '" + TxtInvoiceNo.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode= '" + TxtLocationCode.Text + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }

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
                        
                        //CmbInvType.Text = "Taxable";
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
                    if (CmbInvType.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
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


                    if (CmbInvType.Text != "")
                     {

              if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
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
                if (CmbInvType.Text != "")
                {
                 
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please select the Invoice Type",SW.strCompanyName);
                }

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
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            lblsaretno.Visible = false;
            label3.Visible = true;

        }
        public void LoadReport()
        {
            try
            {
                GrdInv.Cols = 14;
                GrdInv.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                int licolwidth = 0;
                dt = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "FirstLevel");
                dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");

                 if (dt.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Invoice No";
                    GrdInv[0, 1] = "InvoiceDate Date";
                    GrdInv[0, 2] = "Customer Name";
                    GrdInv[0, 3] = "EXTaxPer";
                    GrdInv[0, 4] = "EDAmount";
                    GrdInv[0, 5] = "CessAmount";
                    GrdInv[0, 6] = "SHAmount";
                    GrdInv[0, 7] = "Scheme Amt";
                    GrdInv[0, 8] = "Other Discount";
                    GrdInv[0, 9] = "Cash Discount";
                    GrdInv[0, 10] = "Net Taxable Value";
                    GrdInv[0, 11] = "RateOfTax";
                    GrdInv[0, 12] = "Tax Amount";
                    GrdInv[0, 13] = "Total Amount";
            

                    GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 250);
                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = dt.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dt.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dt.Rows[i]["EXTaxPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dt.Rows[i]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dt.Rows[i]["CessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dt.Rows[i]["SHAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dt.Rows[i]["SchemeAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dt.Rows[i]["OtherDiscount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dt.Rows[i]["CashDiscount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dt.Rows[i]["NetTaxableValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dt.Rows[i]["RateOfTax"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dt.Rows[i]["TaxAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dt.Rows[i]["TotalAmount"].ToString();

                        if (dtL1.Rows.Count > 0)
                        {
                            for (int k = 0; k < dtL1.Rows.Count; k++)
                            {
                       
                                if (dt.Rows[i]["InvoiceNo"].ToString() == dtL1.Rows[k]["InvoiceNo"].ToString())
                                {
                                    GrdInv.Rows = GrdInv.Rows + 1;
                                    //if(k == 0)
                                    //{
                                    //    GrdInv[GrdInv.Rows + 1, 2] = "ItemCode";
                                    //    GrdInv[GrdInv.Rows + 1, 3] = "Item Name";
                                    //    GrdInv[GrdInv.Rows + 1, 4] = "Quantity";
                                    //    GrdInv[GrdInv.Rows + 1, 5] = "Uom";
                                    //    GrdInv[GrdInv.Rows + 1, 6] = "Rate";
                                    //    GrdInv[GrdInv.Rows + 1, 7] = "TotalAmount";
                                    //    GrdInv.Rows = GrdInv.Rows + 1;
                                    //}
                                    GrdInv.set_IsSubtotal(GrdInv.Rows - 1, false);
                                    GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[k]["ProductCode"].ToString();
                                    GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[k]["ProductName"].ToString();
                                    GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[k]["Qty"].ToString();
                                    GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[k]["Uom"].ToString();
                                    GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[k]["Rate"].ToString();
                                    GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[k]["Amount"].ToString();
                                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, true);
                                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.DarkBlue);
                                    //GrdInv.set_IsCollapsed(GrdInv.Rows - 1, true);
                                }
                            }

                        }
                        j++;
                    }
                    for (int i = 0; i < GrdInv.Cols; i++)
                    {
                        if (i != 3)
                        {
                            licolwidth = licolwidth + GrdInv.get_ColWidth(i);
                        }
                    }

                    GrdInv.set_ColWidth(3, (GrdInv.Width - licolwidth) - 25);

                    for (int i = 1; i < GrdInv.Rows - 1; i++)
                    {
                        if (GrdInv.get_IsSubtotal(i) != true)
                        {
                            GrdInv.set_IsCollapsed(i, true);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReport1()
        {
            try
            {
                GrdInv.Cols = 25;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                //int licolwidth = 0;
                dtM = Bl.SelectInvoiceDetailedRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed");
                //dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");

                if (dtM.Rows.Count > 0)
                {
                    //GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Location Code";
                    GrdInv[0, 1] = "Location Name";
                    GrdInv[0, 2] = "Invoice No";
                    GrdInv[0, 3] = "Invoice Date";
                    GrdInv[0, 4] = "Customer Code";
                    GrdInv[0, 5] = "Customer Name";
                    GrdInv[0, 6] = "Category";
                    GrdInv[0, 7] = "Item Code";
                    GrdInv[0, 8] = "Item Name";
                    GrdInv[0, 9] = "Model";
                    GrdInv[0, 10] = "Quanlity";
                    GrdInv[0, 11] = "Unit Price";
                    GrdInv[0, 12] = "Basic value";
                    GrdInv[0, 13] = "Acc Rate";
                    GrdInv[0, 14] = "Acc value";
                    GrdInv[0, 15] = "ED %";
                    GrdInv[0, 16] = "ED Amount";
                    GrdInv[0, 17] = "Scheme Qty";
                    GrdInv[0, 18] = "Scheme Amount";
                    GrdInv[0, 19] = "Special Discount";
                    GrdInv[0, 20] = "Cash Discount";
                    GrdInv[0, 21] = "Net Sale";
                    GrdInv[0, 22] = "Sale Tax %";
                    GrdInv[0, 23] = "Sale Tax Amount";
                    GrdInv[0, 24] = "Total Amount";
                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 100);
                    GrdInv.set_ColWidth(1, 150);
                    GrdInv.set_ColWidth(2, 200);
                    GrdInv.set_ColWidth(3, 100);
                    GrdInv.set_ColWidth(4, 100);
                    GrdInv.set_ColWidth(5, 200); 
                    GrdInv.set_ColWidth(6, 150); 
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 200);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100); 
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 100);
                    GrdInv.set_ColWidth(15, 100);
                    GrdInv.set_ColWidth(16, 100);
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                    GrdInv.set_ColWidth(21, 100);
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        //GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        //GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["SubGroupName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["ProductCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["ItemName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["Model"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["Quantity"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Rate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Value"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["AccRate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["AccValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["EDPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["SchemeQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["SchemeAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["SpClDisAmt1"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["CashDiscount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["NetTaxableValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["RateOfTax"].ToString();
                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["TaxAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["TotalAmount"].ToString();
                        j++;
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



        public void LoadSalesReturnReport()
        {
            try
            {
                GrdInv.Cols = 27;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                //int licolwidth = 0;
                dtM = Bl.SelectInvoiceDetailedRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SalesReturnDetailed");
                //dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");

                if (dtM.Rows.Count > 0)
                {
                    //GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Location Code";
                    GrdInv[0, 1] = "Location Name";
                    GrdInv[0, 2] = "SalesReturn No";
                    GrdInv[0, 3] = "SalesReturn Date";
                    GrdInv[0, 4] = "Customer Code";
                    GrdInv[0, 5] = "Customer Name";
                    GrdInv[0, 6] = "Category";
                    GrdInv[0, 7] = "Product Code";
                    GrdInv[0, 8] = "Item Name";
                    GrdInv[0, 9] = "Model";
                    GrdInv[0, 10] = "Quantity";
                    GrdInv[0, 11] = "Unit Price";
                    GrdInv[0, 12] = "Basic value";
                    GrdInv[0, 13] = "Acc Rate";
                    GrdInv[0, 14] = "Acc value";
                    GrdInv[0, 15] = "ED %";
                    GrdInv[0, 16] = "ED Amount";
                    GrdInv[0, 17] = "Scheme Qty";
                    GrdInv[0, 18] = "Scheme Amount";
                    GrdInv[0, 19] = "Special Discount";
                    GrdInv[0, 20] = "Cash Discount";
                    GrdInv[0, 21] = "Net Sale";
                    GrdInv[0, 22] = "Missing Spare value";
                    GrdInv[0, 23] = "Missing Vat Amount";
                    GrdInv[0, 24] = "Sale Tax %";
                    GrdInv[0, 25] = "Sale Tax Amount";
                    GrdInv[0, 26] = "Total Amount";
                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 100);
                    GrdInv.set_ColWidth(1, 150);
                    GrdInv.set_ColWidth(2, 200);
                    GrdInv.set_ColWidth(3, 100);
                    GrdInv.set_ColWidth(4, 100);
                    GrdInv.set_ColWidth(5, 200);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 200);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100);
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 100);
                    GrdInv.set_ColWidth(15, 100);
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
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        //GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        //GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["SalesReturnNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["SubGroupName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["ItemCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["ItemName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["Model"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["ReceivedQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Rate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Amount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["AccRate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["AccValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["EDPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["SchemeQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["SchemeAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["SpClDisAmt1"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["CashDiscount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["NetTaxableValue"].ToString();
                        DataTable Missparevalue = Bl.SelectInvoiceDetailedRpt("", "", MdlAuto.StrAccYear, Convert.ToString(dtM.Rows[i]["SalesReturnNo"].ToString()), "", "", Convert.ToString(dtM.Rows[i]["ItemCode"].ToString()), "MissItem");
                        if (Missparevalue.Rows.Count > 0)
                        {
                            Double Amt = Math.Round(Convert.ToDouble(Missparevalue.Rows[0]["Amount"].ToString()));
                            GrdInv[GrdInv.Rows - 1, 22] = SW.STRndFormatNo(Amt,2);
                            GrdInv[GrdInv.Rows - 1, 23] = SW.STRndFormatNo(Math.Round((Amt * 14.50) / 100),2);
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 22] = 0.00;
                            GrdInv[GrdInv.Rows - 1, 23] = 0.00;
                        }

                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["RateOfTax"].ToString();
                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["TaxAmount"].ToString();
                        Double TotAmt = Convert.ToDouble(dtM.Rows[i]["TotalAmount"].ToString());
                        Double FinalAmt = TotAmt-(Convert.ToDouble(GrdInv[GrdInv.Rows - 1, 22]) + Convert.ToDouble(GrdInv[GrdInv.Rows - 1, 23]));

                        GrdInv[GrdInv.Rows - 1, 26] = FinalAmt;

                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 10; c < GrdInv.Cols; c++)
                    {
                        if (c != 11 && c != 15 && c != 24 && c != 13 && c != 14)
                        {
                            GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");

                            GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                    }
                    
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
                if (CmbInvType.Text != "")
                {
                    if (CmbInvType.Text == "Sales Return")
                    {
                        LoadSalesReturnReport();
                    }
                    else
                    {
                        if (CmbType.Text != "")
                        {
                            if (CmbType.Text == "Summary")
                            {
                                LoadReport();

                                GrdInv.AutoSizeCol(1, 50);
                                GrdInv.AutoSizeCol(3, 15);
                                SW.SWRowHeaderNoComp(_flex);
                            }
                            else
                            {
                                LoadReport1();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Choose the Report Type");
                        }
                    }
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

        private void TxtCustCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtInvoiceNo.Clear();
            CmbInvType.SelectedIndex = -1;
            CmbPrint.SelectedIndex = 0;
            GrdInv.Rows = 1;
        }

        private void CmbInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            if (CmbInvType.Text == "Sales Return")
            {
                lblsaretno.Visible = true;
                label3.Visible = false;
            }
            else
            {
                lblsaretno.Visible = false;
                label3.Visible = true;
            }
        }
    }
}
