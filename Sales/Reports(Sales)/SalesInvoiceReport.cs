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
    public partial class SalesInvoiceReport: Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public SalesInvoiceReport()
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
            label3.Visible = true;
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

                    case "Customer":
                        if (CmbTally.Checked == true)
                        {
                           
                            string string4 = "select distinct  b.CustomerCode,b.CustomerName from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.invoiceno=" + "'" + TxtInvoiceNo.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "Customer", "b.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                         
                        }
                        else
                        {
                            if (CmbInvType.Text != "Export Invoice")
                            {
                                string string4 = "select distinct CustomerCode,CustomerName from ViwInvoiceSalesReport where CustomerCode<>''  and  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                                if (TxtProdCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                                }

                                if (TxtInvoiceNo.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "invoiceno=" + "'" + TxtInvoiceNo.Text + "'";
                                }
                                if (TxtSalesType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                                }
                                if (TxtContractType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                                }
                                if (TxtCatCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                SW.SWComSearch(string4, "Customer", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                string string4 = "select distinct CustomerCode,CustomerName from tbl_Exportinvhd where CustomerCode<>''  and  ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and AccYear ='" + MdlAuto.StrAccYear + "'";
                                if (TxtProdCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                                }

                                if (TxtInvoiceNo.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "ExportInvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                                }
                                if (TxtSalesType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                                }
                                if (TxtContractType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                                }
                                if (TxtCatCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                SW.SWComSearch(string4, "Customer", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "Invoice":
                        if (CmbTally.Checked == true)
                        {

                            //if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd1 a,tbl_invoicedt1 b where a.InvoiceNo=b.InvoiceNo and a.InvoiceType='" + CmbInvType.Text + "' and a.CustomerCode= '" + TxtCustCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and b.PartCode= '" + TxtProdCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd1 where InvoiceType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd1 where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd1 a, Tbl_invoiceDt1 b where a.invoiceno =b.invoiceno and InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and b.PartCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            string string4 = "select distinct  b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        }
                        else
                        {
                            if (CmbInvType.Text != "Export Invoice")
                            {

                                string string4 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceSalesReport  Where Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                                if (TxtProdCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                                }

                                if (TxtCustCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtSalesType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                                }
                                if (TxtContractType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                                }
                                if (TxtCatCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                SW.SWComSearch(string4, "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                string string4 = "select distinct  ExportInvoiceNo,ExportInvoiceDt from tbl_Exportinvhd  Where ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and AccYear ='" + MdlAuto.StrAccYear + "' ";

                                if (TxtProdCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                                }

                                if (TxtCustCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtSalesType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                                }
                                if (TxtContractType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                                }
                                if (TxtCatCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                SW.SWComSearch(string4, "Invoice", "ExportInvoiceNo", "ExportInvoiceDt", this, "where", " Export Invoice No", " Export Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        break;

                    case "Product":
                        if (CmbTally.Checked == true)
                        {


                            string string4 = "select distinct  a.PartCode,a.PartName,C.CustomerPartNo from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "Product", "a.PartCode", "a.PartName", this, "where", "Part Code", "Part Name", ",C.CustomerPartNo", "Customer PartNo ", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                            
                            //if (TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //    {
                            //        SW.SWComSearch("select distinct b.PartCode,b.PartName  from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b where a.InvoiceNo = b.InvoiceNo  and a.InvoiceType='" + CmbInvType.Text + "' and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.PartCode", "b.PartName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //    }
                            //    else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //    {
                            //        SW.SWComSearch("select distinct b.PartCode,b.PartName  from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b where a.InvoiceNo = b.InvoiceNo  and a.InvoiceType='" + CmbInvType.Text + "' and a.CustomerCode= '" + TxtCustCode.Text + "'and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.PartCode", "b.PartName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //    }
                            //    else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //    {
                            //        SW.SWComSearch("select distinct b.PartCode,b.PartName  from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b  where a.InvoiceNo = b.InvoiceNo and   a.InvoiceType='" + CmbInvType.Text + "' and a.invoiceNo= '" + TxtInvoiceNo.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.PartCode", "b.PartName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //    }
                            //    else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //    {
                            //        SW.SWComSearch("select distinct b.PartCode,b.PartName  from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b  where a.InvoiceNo = b.InvoiceNo  and a.InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and CustomerCode= '" + TxtCustCode.Text + "' and a.InvoiceNo= '" + TxtInvoiceNo.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode= '" + TxtLocationCode.Text + "'", "Product", "b.PartCode", "b.PartName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //    }
                            //}
                        }
                        else
                        {
                            string string4 = "select distinct  PartCode,PartName,CustomerPartNo from ViwInvoiceSalesReport Where Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "Product", "PartCode", "PartName", this, "where", "Part Code", "Part Name", "Desc", "CustomerPartNo ", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        break;
                          case "Category":
                        if (CmbTally.Checked == true)
                        {
                            string string4 = "select distinct SubGroup,Category  from ViwTallyinvoice1 where  BillDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'  and InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "BillNoSubStk=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CusCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            //if (TxtProdCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            //}

                            //if (TxtCatCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            //}
                            SW.SWComSearch(string4, "Category", "SubGroup", "Category", this, "where", "Category Code", "Category Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        else
                        {

                            string string4 = " select distinct SubGroup,SubGroupName from ViwInvoiceSalesReport Where Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";
                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            //if (TxtCatCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            //}
                            SW.SWComSearch(string4, "Category", "SubGroup", "SubGroupName", this, "where", "Category Code", "Category Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        break;
                          case "SalesType":
                        if (CmbTally.Checked == true)
                        {
                            string string4 = "select distinct SalesType  from ViwTallyinvoice1 where  BillDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'  and InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "BillNoSubStk=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CusCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            //if (TxtProdCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            //}

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "SubGroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "SalesType", "SalesType", "", this, "where", "Sales Type", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        else
                        {

                            string string4 = "  select distinct SalesType  from ViwInvoiceSalesReport Where SalesType<>'' And  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "SalesType", "SalesType", "", this, "where", "Sales Type", " ", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;

                          case "ContractType":
                        if (CmbTally.Checked == true)
                        {
                            string string4 = "select distinct ContractType  from ViwTallyinvoice1 where  BillDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'  and InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "BillNoSubStk=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CusCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            //if (TxtContractType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            //}
                            //if (TxtProdCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            //}

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "ContractType", "ContractType", "", this, "where", "Contract Type", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        else
                        {

                            string string4 = "  select distinct ContractType  from ViwInvoiceSalesReport  Where ContractType<>'' And Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "ContractType", "ContractType", "", this, "where", "Contract Type", " ", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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

                    case "Category":
                        TxtCatCode.Text=FrmView.listvar;
                        TxtCatName.Text = FrmView.ListSubVar;
                       
                        break;
                    case "SalesType":
                        TxtSalesType.Text = FrmView.listvar;
                        break;
                    case "ContractType":
                        TxtContractType.Text = FrmView.listvar;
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
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
            DtTally.Rows.Clear();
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
            TxtInvoiceNo.Text = "";
            TxtSalesType.Text = "";
            TxtContractType.Text = "";
            TxtCatCode.Text = "";
            TxtCatName.Text = "";


            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            //lblsaretno.Visible = false;
            label3.Visible = true;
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
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed",TxtCatCode.Text,TxtSalesType.Text,TxtContractType.Text,"","","");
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
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 17;

                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport",TxtCatCode.Text,TxtSalesType.Text,TxtContractType.Text,"","","");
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

        DataTable DtTally = new DataTable();
        public void TallyInvoiceReport1()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 0;
                GrdInv.Cols = 22;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text,"","","");
                if (dtL1.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                    //GrdInv.DataSource = DtTally;
                    SW.SWRowHeaderNoComp(GrdInv);
                    GrdInv.AutoSizeCols();
                    GrdInv[0, 0] = "Type";
                    GrdInv[0, 1] = "Bill No SubStk";
                    GrdInv[0, 2] = "Bill Date";

                    GrdInv[0, 3] = "CustName";
                    GrdInv[0, 4] = "PartyGSTIN";
                    GrdInv[0, 5] = "CusCode";
                    GrdInv[0, 6] = "Category";
                    GrdInv[0, 7] = "ItemValue";
                    GrdInv[0, 8] = "Packing";
                    GrdInv[0, 9] = "AmorAdd";
                    GrdInv[0, 10] = "Freight";
                    GrdInv[0, 11] = "SubTotal";
                    GrdInv[0, 12] = "CGSTPer";
                    GrdInv[0, 13] = "CGSTAmount";
                    GrdInv[0, 14] = "SGSTPer";
                    GrdInv[0, 15] = "SGSTAmount";
                    GrdInv[0, 16] = "IGSTPer";
                    GrdInv[0, 17] = "IGSTAmount";
                    //GrdInv[0, 18] = "AmorLessAmt";
                    GrdInv[0, 18] = "TCS";
                    GrdInv[0, 19] = "NetAmount";
                    GrdInv[0, 20] = "RoundOff";
                    GrdInv[0, 21] = "Round";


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
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                    GrdInv.set_ColWidth(21, 100);
                    //GrdInv.set_ColWidth(22, 100);


                    int j = 0;
                    for (int i = 0; i < dtL1.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtL1.Rows[i]["BillNoSubStk"].ToString();                      
                        //GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["BillDate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["PartyGSTIN"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["CusCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["Category"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
                        GrdInv[GrdInv.Rows - 1, 8] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                       //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);

                        double a = 0.00;
                        double b = 0.00;
                        double c = 0.00;
                        a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                        GrdInv[GrdInv.Rows - 1, 21] = Math.Round(a, 2).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 22] = a;
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 6; c <= 21; c++)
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

        private void BtnProcess_Click(object sender, EventArgs e)
 
        {
            try
            {
            LoadReport2();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //public void ExportInvoice()
        //{
        //    try
        //    {
        //        GrdInv.DataSource = null;
        //        GrdInv.Rows = 1;
        //        GrdInv.Cols = 22;
        //        GrdInv.FixedRows = 1;
        //        GrdInv.FixedCols = 1;
        //        DataTable dtM = new DataTable();
        //        DataTable dtL1 = new DataTable();
        //        DataTable dtL2 = new DataTable();
        //        dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, MdlAuto.StrAccYear, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Export Invoice", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text);
        //        if (dtM.Rows.Count > 0)
        //        {
        //            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
        //            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
        //            GrdInv.AllowDragging = AllowDraggingEnum.Both;
        //            GrdInv.AllowFreezing = AllowFreezingEnum.Both;

        //            GrdInv[0, 0] = "Export Invoice No";
        //            GrdInv[0, 1] = "Export Invoice Dt";
        //            GrdInv[0, 2] = "Voucher Type";
        //            GrdInv[0, 3] = "Customer Code";
        //            GrdInv[0, 4] = "Customer Name";
        //            GrdInv[0, 5] = "Part No";
        //            GrdInv[0, 6] = "Part Name";
        //            GrdInv[0, 7] = "Customer Part No";
        //            GrdInv[0, 8] = "Wo no";
        //            GrdInv[0, 9] = "Wo date";
        //            GrdInv[0, 10] = "IEC No";
        //            GrdInv[0, 11] = "Qty";
        //            GrdInv[0, 12] = "Basic Rate";
        //            GrdInv[0, 13] = "Amount";
        //            GrdInv[0, 14] = "Packing Rate";
        //            GrdInv[0, 15] = "Packing Amount";
        //            GrdInv[0, 16] = "Frieght Rate";
        //            GrdInv[0, 17] = "Frieght Amount";
        //            GrdInv[0, 18] = "IGST Per";
        //            GrdInv[0, 19] = "IGST Amount";
        //            GrdInv[0, 20] = "Cess Per";
        //            GrdInv[0, 21] = "Cess Amount";
                 
        //            GrdInv.set_ColWidth(0, 200);
        //            GrdInv.set_ColWidth(1, 100);
        //            GrdInv.set_ColWidth(2, 150);
        //            GrdInv.set_ColWidth(3, 200);
        //            GrdInv.set_ColWidth(4, 150);
        //            GrdInv.set_ColWidth(5, 150);
        //            GrdInv.set_ColWidth(6, 150);
        //            GrdInv.set_ColWidth(7, 100);
        //            GrdInv.set_ColWidth(8, 100);
        //            GrdInv.set_ColWidth(9, 100);
        //            GrdInv.set_ColWidth(10, 100);
        //            GrdInv.set_ColWidth(11, 100);
        //            GrdInv.set_ColWidth(12, 100);
        //            GrdInv.set_ColWidth(13, 150);
        //            GrdInv.set_ColWidth(14, 100);
        //            GrdInv.set_ColWidth(15, 150);
        //            GrdInv.set_ColWidth(16, 100);
        //            GrdInv.set_ColWidth(17, 100);
        //            GrdInv.set_ColWidth(18, 100);
        //            GrdInv.set_ColWidth(19, 100);
        //            GrdInv.set_ColWidth(20, 100);
        //            GrdInv.set_ColWidth(21, 100);
                  


        //            int j = 0;
        //            for (int i = 0; i < dtM.Rows.Count; i++)
        //            {
        //                GrdInv.Rows = GrdInv.Rows + 1;
        //                GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["ExportInvoiceNo"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
        //                GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["Type"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerCode"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartNo"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartName"].ToString();
                        
        //                GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["CustomerPartNo"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["Wono"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["Wodt"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["IECno"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Qty"];
        //                GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Rate"];
        //                GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["TotalINR"];
        //                GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["PackRate"];
        //                GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["PackAmount"];
        //                GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["FrieghtRate"];
        //                GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["FrieghtAmount"];
        //                GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["IGSTPer"];

        //                GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["IGSTAmount"];
        //                GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["CessPer"];

        //                GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["CessAmount"];

        //                j++;
        //            }
        //            GrdInv.Subtotal(AggregateEnum.Clear);
        //            for (int c = 11; c < 21; c++)
        //            {
        //                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
        //                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        //    }
        //}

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
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
        public void LoadReport2()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 25;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoice(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;
           

                    GrdInv[0, 0] = "Type";
                    GrdInv[0, 1] = "Bill No";
                    GrdInv[0, 2] = "Bill Date";
                    GrdInv[0, 3] = "Customer Code";
                    GrdInv[0, 4] = "Customer Name";
                    GrdInv[0, 5] = "Qty";
                    GrdInv[0, 6] = "Rate";
                    GrdInv[0, 7] = "Amount";
                    GrdInv[0, 8] = "Packing";
                    GrdInv[0, 9] = "Amortisation Amount";
                    GrdInv[0, 10] = "Freight Amount";
                    GrdInv[0, 11] = "Sub Total";
                    GrdInv[0, 12] = "GSTPer";
                    GrdInv[0, 13] = "CGSTPer";
                    GrdInv[0, 14] = "CGSTAmount";
                    GrdInv[0, 15] = "SGSTPer";
                    GrdInv[0, 16] = "SGSTAmount";
                    GrdInv[0, 17] = "IGSTPer";
                    GrdInv[0, 18] = "IGSTAmount";
                    // GrdInv[0, 18] = "Cenvat";
                    GrdInv[0, 19] = "UTGSTPer";
                    GrdInv[0, 20] = "UTGSTAmount";
                    GrdInv[0, 21] = "Net Amount";
                    GrdInv[0, 22] = "HSN NO";
                    GrdInv[0, 23] = "State";
                    GrdInv[0, 24] = "GSTInNo";
                    //GrdInv[0, 31] = "Remarks";
                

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
                    //GrdInv.set_ColWidth(25, 100);
                    //GrdInv.set_ColWidth(26, 100);
                    //GrdInv.set_ColWidth(27, 200);
                    //GrdInv.set_ColWidth(28, 200);

                    //GrdInv.set_ColWidth(29, 200);
                    //GrdInv.set_ColWidth(30, 200);

                    //GrdInv.set_ColWidth(31, 200);




                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd-MM-yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();

                        //GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["Category"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartCode"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["PONo"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["PODate"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["CustomerPONo"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["PartName"].ToString();

                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["Qty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["BasicRate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["Amount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["PackAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["AmorAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["ForwardingAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = Math.Round(Convert.ToDouble(dtM.Rows[i]["Amount"].ToString()) + Convert.ToDouble(dtM.Rows[i]["PackAmt"].ToString()) +
                            Convert.ToDouble(dtM.Rows[i]["AmorAmount"].ToString()) + Convert.ToDouble(dtM.Rows[i]["ForwardingAmt"].ToString()),2);
                       
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["GstPer"];
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["EDPer"];
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["EDAmt"];
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["TaxPer"];
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["TaxAmt"];
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["SerTaxPer"];
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["SerTaxAmt"];
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["SBcessPer"];

                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["SBcessAmount"];
                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["TotalAmount"];

                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["TariffNo"];
                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["State"];


                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["GstInNo"];
                        //GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["Remarks"].ToString();
           
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 5; c < 22; c++)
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
        //public void TallyLoadReport2()
        //{
        //    try
        //    {
        //        DtTally.Rows.Clear();
        //        GrdInv.Rows = 1;
        //        GrdInv.Cols = 0;
        //        GrdInv.Cols = 25;
        //        GrdInv.FixedRows = 1;
        //        GrdInv.FixedCols = 1;
        //        DataTable dtL1 = new DataTable();
        //        DataTable dtL2 = new DataTable();
        //        dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text);
        //        if (dtL1.Rows.Count > 0)
        //        {
        //            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
        //            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
        //            GrdInv.AllowDragging = AllowDraggingEnum.Both;
        //            GrdInv.AllowFreezing = AllowFreezingEnum.Both;
        //            //GrdInv.DataSource = DtTally;
        //            SW.SWRowHeaderNoComp(GrdInv);
        //            GrdInv.AutoSizeCols();
        //            GrdInv[0, 0] = "Type";
        //            GrdInv[0, 1] = "Bill No SubStk";
        //            GrdInv[0, 2] = "Bill Date";
        //            GrdInv[0, 3] = "CustName";
        //            GrdInv[0, 4] = "PartyGSTIN";
        //            GrdInv[0, 5] = "State";
        //            GrdInv[0, 6] = "CusCode";
        //            GrdInv[0, 7] = "Category";
        //            GrdInv[0, 8] = "ItemValue";
        //            GrdInv[0, 9] = "Packing";
        //            GrdInv[0, 10] = "AmorAdd";
        //            GrdInv[0, 11] = "Freight";
        //            GrdInv[0, 12] = "SubTotal";
        //            GrdInv[0, 13] = "CGSTPer";
        //            GrdInv[0, 14] = "CGSTAmount";
        //            GrdInv[0, 15] = "SGSTPer";
        //            GrdInv[0, 16] = "SGSTAmount";
        //            GrdInv[0, 17] = "IGSTPer";
        //            GrdInv[0, 18] = "IGSTAmount";
        //            GrdInv[0, 19] = "AmorLessAmt";
        //            GrdInv[0, 20] = "TCS";
        //            GrdInv[0, 21] = "NetAmount";
        //            GrdInv[0, 22] = "RoundOff";
        //            GrdInv[0, 23] = "Round";
        //            GrdInv[0, 24] = "HSNCODE";


        //            //GrdInv.OutlineCol = 0;
        //            GrdInv.set_ColWidth(0, 200);
        //            GrdInv.set_ColWidth(1, 100);
        //            GrdInv.set_ColWidth(2, 150);
        //            GrdInv.set_ColWidth(3, 200);
        //            GrdInv.set_ColWidth(4, 150);
        //            GrdInv.set_ColWidth(5, 150);
        //            GrdInv.set_ColWidth(6, 100);
        //            GrdInv.set_ColWidth(7, 100);
        //            GrdInv.set_ColWidth(8, 100);
        //            GrdInv.set_ColWidth(9, 100);
        //            GrdInv.set_ColWidth(10, 100);
        //            GrdInv.set_ColWidth(11, 100);
        //            GrdInv.set_ColWidth(12, 100);
        //            GrdInv.set_ColWidth(13, 100);
        //            GrdInv.set_ColWidth(14, 120);
        //            GrdInv.set_ColWidth(15, 100);
        //            GrdInv.set_ColWidth(16, 100);
        //            GrdInv.set_ColWidth(17, 100);
        //            GrdInv.set_ColWidth(18, 100);
        //            GrdInv.set_ColWidth(19, 100);
        //            GrdInv.set_ColWidth(20, 100);
        //            GrdInv.set_ColWidth(21, 100);
        //            GrdInv.set_ColWidth(22, 100);
        //            GrdInv.set_ColWidth(23, 100);
        //            GrdInv.set_ColWidth(24, 100);


        //            int j = 0;
        //            for (int i = 0; i < dtL1.Rows.Count; i++)
        //            {
        //                GrdInv.Rows = GrdInv.Rows + 1;
        //                GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["Type"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 1] = dtL1.Rows[i]["BillNoSubStk"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["BillDate"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustName"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["PartyGSTIN"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 5] = SW.SWGet_Name("State","Tbl_CustomerHt","CustomerCode", dtL1.Rows[i]["CusCode"].ToString());
        //                GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["CusCode"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["Category"].ToString();
        //                GrdInv[GrdInv.Rows - 1, 8] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
        //                GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
        //                GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
        //                GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
        //                GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
        //                GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
        //                GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
        //                //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
        //                GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
        //                GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
        //                GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
        //                GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
        //                GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
        //                GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
        //                GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
        //                GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);
        //                GrdInv[GrdInv.Rows - 1, 24] ="";

        //                double a = 0.00;
        //                double b = 0.00;
        //                double c = 0.00;
        //                a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
        //                GrdInv[GrdInv.Rows - 1, 23] = Math.Round(a, 2).ToString("F2");
        //                //GrdInv[GrdInv.Rows - 1, 22] = a;
        //                j++;
        //            }
        //            GrdInv.Subtotal(AggregateEnum.Clear);
        //            for (int c = 6; c <= 23; c++)
        //            {
        //                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
        //                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        //    }
        //}
        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Location");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                    //Environment.Exit(0);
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

            //if (CmbInvType.Text == "Export Invoice")
            //{
            //    label5.Visible = false;
            //    TxtProdCode.Visible = false;
            //    TxtProdName.Visible = false;
            //    label8.Visible=false;
            //        TxtCatCode.Visible=false;
            //        TxtCatName.Visible=false;

            //            label9.Visible=false;
            //            TxtSalesType.Visible=false;
            //            label10.Visible = false;
            //                TxtContractType.Visible=false;
            //}
            //else
            //{
            //    label5.Visible = true;
            //    TxtProdCode.Visible = true;
            //    TxtProdName.Visible = true;
            //    label8.Visible = true;
            //    TxtCatCode.Visible = true;
            //    TxtCatName.Visible = true;

            //    label9.Visible = true;
            //    TxtSalesType.Visible = true;
            //    label10.Visible = true;
            //    TxtContractType.Visible = true;
            //}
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
                DtTally.Rows.Clear();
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
                TxtInvoiceNo.Text = "";
                TxtSalesType.Text = "";
                TxtContractType.Text = "";
                TxtCatCode.Text = "";
                TxtCatName.Text = "";
            }
            else
            {
                DtTally.Rows.Clear();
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
                TxtInvoiceNo.Text = "";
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
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesInvoiceRpt");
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

       
    }
}
