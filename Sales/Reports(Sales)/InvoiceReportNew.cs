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
using Excel = Microsoft.Office.Interop.Excel;


namespace SWOT_MFG
{
    public partial class InvoiceReportNew : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public InvoiceReportNew()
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
            //CmbInvType.Text = "Manufacturing";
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
                        //if (CmbTally.Checked == true)
                        //{
                          
                        //    string string4 = "select distinct  b.CustomerCode,b.CustomerName from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

                        //    if (TxtProdCode.Text != "")
                        //    {
                        //        string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                        //    }

                        //    if (TxtInvoiceNo.Text != "")
                        //    {
                        //        string4 = string4 + "and" + " " + "a.invoiceno=" + "'" + TxtInvoiceNo.Text + "'";
                        //    }
                        //    if (TxtSalesType.Text != "")
                        //    {
                        //        string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                        //    }
                        //    if (TxtContractType.Text != "")
                        //    {
                        //        string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                        //    }
                        //    if (TxtCatCode.Text != "")
                        //    {
                        //        string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //    }
                        //    if(TxtBussinessVertical.Text != "")
                        //    {
                        //        string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                        //    }
                        //    SW.SWComSearch(string4, "Customer", "b.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                         
                        //}
                        //else
                        //{
                        //    if (CmbInvType.Text == "Supplementary")
                        //    {
                        //        string string4 = "select distinct CustomerCode,CustomerName from ViwInvoiceNewRptSupple where CustomerCode<>''  and  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and AccountYear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                        //        if (TxtProdCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                        //        }

                        //        if (TxtInvoiceNo.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "invoiceno=" + "'" + TxtInvoiceNo.Text + "'";
                        //        }
                        //        if (TxtSalesType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                        //        }
                        //        if (TxtContractType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                        //        }
                        //        if (TxtCatCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //        }
                        //        SW.SWComSearch(string4, "Customer", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        //    }

                        //    else if (CmbInvType.Text != "Export Invoice")
                        //    {
                        //        string string4 = "select distinct CustomerCode,CustomerName from ViwInvoiceNewRpt where CustomerCode<>''  and  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                        //        if (TxtProdCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                        //        }

                        //        if (TxtInvoiceNo.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "invoiceno=" + "'" + TxtInvoiceNo.Text + "'";
                        //        }
                        //        if (TxtSalesType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                        //        }
                        //        if (TxtContractType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                        //        }
                        //        if (TxtCatCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //        }
                        //        SW.SWComSearch(string4, "Customer", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        //    }

                        //    else
                        //    {
                        //        string string4 = "select distinct a.CustomerCode,a.CustomerName from tbl_Exportinvhd a,tbl_customerht b where a.CustomerCode=b.CustomerCode and a.CustomerCode<>''  and  a.ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                        //        if (TxtProdCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                        //        }

                        //        if (TxtInvoiceNo.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.ExportInvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                        //        }
                        //        if (TxtSalesType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                        //        }
                        //        if (TxtContractType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                        //        }
                        //        if (TxtCatCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //        }
                        //        if (TxtBussinessVertical.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                        //        }
                        //        SW.SWComSearch(string4, "Customer", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }
                        //}





                        if (MdlAuto.CompanyName == "MODERN GENERAL INDUSTRIES")
                        {
                            if (CmbTally.Checked == true)
                            {
                                if (CmbInvType.Text == "Manufacturing")
                                {

                                    string string4 = "select distinct  b.CustomerCode,b.CustomerName from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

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
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    SW.SWComSearch(string4, "Customer", "b.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }

                                else if (CmbInvType.Text == "Supplementary")
                                {
                                    string string4 = "select distinct  a.SupplierCode,a.SupplierName from Tbl_DebitNoteHt A,Tbl_DebitNoteDt b where A.DebitNoteNo=b.DebitNoteNo and  a.DebitNoteDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccountYear  ='" + MdlAuto.StrAccYear + "' and a.Type='" + CmbInvType.Text + "'";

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
                                    SW.SWComSearch(string4, "Customer", "a.SupplierCode", "a.SupplierName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                                }
                                else
                                {

                                    string string4 = "select distinct  b.CustomerCode,b.CustomerName from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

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
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    SW.SWComSearch(string4, "Customer", "b.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }

                            }
                            else
                            {
                                if (CmbInvType.Text == "Supplementary")
                                {
                                    string string4 = "select distinct  a.SupplierCode,a.SupplierName from Tbl_DebitNoteHt A,Tbl_DebitNoteDt b where A.DebitNoteNo=b.DebitNoteNo and  a.DebitNoteDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccountYear  ='" + MdlAuto.StrAccYear + "' and a.Type='" + CmbInvType.Text + "'";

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

                                else if (CmbInvType.Text != "Export Invoice")
                                {
                                    string string4 = "select distinct CustomerCode,CustomerName from ViwInvoiceNewRpt where CustomerCode<>''  and  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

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
                                    string string4 = "select distinct a.CustomerCode,a.CustomerName from tbl_Exportinvhd a,tbl_customerht b where a.CustomerCode=b.CustomerCode and a.CustomerCode<>''  and  a.ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                                    if (TxtProdCode.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                                    }

                                    if (TxtInvoiceNo.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "a.ExportInvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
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
                                        string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                                    }
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    SW.SWComSearch(string4, "Customer", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                        }


                        else
                        {
                            if (CmbTally.Checked == true)
                            {

                                string string4 = "select distinct  b.CustomerCode,b.CustomerName from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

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
                                if (TxtBussinessVertical.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                }
                                SW.SWComSearch(string4, "Customer", "b.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                if (CmbInvType.Text == "Supplementary")
                                {
                                    string string4 = "select distinct CustomerCode,CustomerName from ViwInvoiceNewRptSupple where CustomerCode<>''  and  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and AccountYear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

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

                                else if (CmbInvType.Text != "Export Invoice")
                                {
                                    string string4 = "select distinct CustomerCode,CustomerName from ViwInvoiceNewRpt where CustomerCode<>''  and  Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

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
                                    string string4 = "select distinct a.CustomerCode,a.CustomerName from tbl_Exportinvhd a,tbl_customerht b where a.CustomerCode=b.CustomerCode and a.CustomerCode<>''  and  a.ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                                    if (TxtProdCode.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                                    }

                                    if (TxtInvoiceNo.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "a.ExportInvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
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
                                        string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                                    }
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    SW.SWComSearch(string4, "Customer", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                        }

                        break;

                    case "Invoice":
                        if (CmbTally.Checked == true)
                        {

                    
                            string string4 = "select distinct  b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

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
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }
                            SW.SWComSearch(string4, "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        }
                        else
                        {
                            if (CmbInvType.Text != "Export Invoice")
                            {

                                string string4 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceNewRpt  Where Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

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
                                string string4 = "select distinct  a.ExportInvoiceNo,a.ExportInvoiceDt from tbl_Exportinvhd a,tbl_customerht b  Where a.CustomerCode=b.CustomerCode and a.ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "' ";

                                if (TxtProdCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                                }

                                if (TxtCustCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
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
                                    string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                if (TxtBussinessVertical.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                }
                                SW.SWComSearch(string4, "Invoice", "a.ExportInvoiceNo", "a.ExportInvoiceDt", this, "where", " Export Invoice No", " Export Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        break;

                    case "Product":
                        if (CmbTally.Checked == true)
                        {


                            string string4 = "select distinct  a.PartCode,a.PartName,C.CustomerPartNo from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and b.CustomerCode=f.CustomerCode and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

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
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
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
                            if (CmbInvType.Text == "Supplementary")
                            {
                                string string4 = "select distinct  a.PartCode,a.PartName,a.CustomerPartNo from ViwInvoiceNewRptSupple a,tbl_customerht b Where b.CustomerCode=a.CustomerCode and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.InvoiceType='" + CmbInvType.Text + "'";

                                if (TxtInvoiceNo.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                                }

                                if (TxtCustCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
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
                                    string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                if (TxtBussinessVertical.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                }
                                SW.SWComSearch(string4, "Product", "a.PartCode", "a.PartName", this, "where", "Part Code", "Part Name", "Desc", "CustomerPartNo ", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }


                            else
                            {

                                string string4 = "select distinct  a.PartCode,a.PartName,a.CustomerPartNo from ViwInvoiceNewRpt a,tbl_customerht b Where b.CustomerCode=a.CustomerCode and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.InvoiceType='" + CmbInvType.Text + "'";

                                if (TxtInvoiceNo.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                                }

                                if (TxtCustCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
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
                                    string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                                }
                                if (TxtBussinessVertical.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                }
                                SW.SWComSearch(string4, "Product", "a.PartCode", "a.PartName", this, "where", "Part Code", "Part Name", "Desc", "CustomerPartNo ", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                        }



                        //if (CmbTally.Checked == true)
                        //{




                        //    if (MdlAuto.CompanyName == "MODERN GENERAL INDUSTRIES")
                        //    {

                        //        if (CmbInvType.Text == "Supplementary")
                        //        {

                        //            string string4 = "select distinct  b.DebitNoteNo,a.DebitNoteDate from Tbl_DebitNoteHt A,Tbl_DebitNoteDt b where A.DebitNoteNo=b.DebitNoteNo and  a.DebitNoteDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.Type='" + CmbInvType.Text + "'";

                        //            if (TxtProdCode.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                        //            }

                        //            if (TxtCustCode.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.SupplierCode=" + "'" + TxtCustCode.Text + "'";
                        //            }
                        //            if (TxtSalesType.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                        //            }
                        //            if (TxtContractType.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                        //            }
                        //            if (TxtCatCode.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //            }
                        //            if (TxtBussinessVertical.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                        //            }
                        //            SW.SWComSearch(string4, "Invoice", "b.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        //        }



                        //        else
                        //        {
                        //            string string4 = "select distinct  b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

                        //            if (TxtProdCode.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                        //            }

                        //            if (TxtCustCode.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                        //            }
                        //            if (TxtSalesType.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                        //            }
                        //            if (TxtContractType.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                        //            }
                        //            if (TxtCatCode.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //            }
                        //            if (TxtBussinessVertical.Text != "")
                        //            {
                        //                string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                        //            }
                        //            SW.SWComSearch(string4, "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        //        }

                        //    }
                        //    else
                        //    {
                        //        string string4 = "select distinct  b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e,tbl_customerht f  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode and b.CustomerCode=f.CustomerCode and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "' and b.InvoiceType='" + CmbInvType.Text + "'";

                        //        if (TxtProdCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                        //        }

                        //        if (TxtCustCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                        //        }
                        //        if (TxtSalesType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                        //        }
                        //        if (TxtContractType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                        //        }
                        //        if (TxtCatCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //        }
                        //        if (TxtBussinessVertical.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "f.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                        //        }
                        //        SW.SWComSearch(string4, "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }

                        //}
                        //else
                        //{
                        //    if (CmbInvType.Text != "Export Invoice")
                        //    {

                        //        string string4 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceNewRpt  Where Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'";

                        //        if (TxtProdCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                        //        }

                        //        if (TxtCustCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "CustomerCode=" + "'" + TxtCustCode.Text + "'";
                        //        }
                        //        if (TxtSalesType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                        //        }
                        //        if (TxtContractType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "ContractType=" + "'" + TxtContractType.Text + "'";
                        //        }
                        //        if (TxtCatCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //        }
                        //        SW.SWComSearch(string4, "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        //    }
                        //    else
                        //    {
                        //        string string4 = "select distinct  a.ExportInvoiceNo,a.ExportInvoiceDt from tbl_Exportinvhd a,tbl_customerht b  Where a.CustomerCode=b.CustomerCode and a.ExportInvoiceDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "' ";

                        //        if (TxtProdCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                        //        }

                        //        if (TxtCustCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                        //        }
                        //        if (TxtSalesType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                        //        }
                        //        if (TxtContractType.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                        //        }
                        //        if (TxtCatCode.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                        //        }
                        //        if (TxtBussinessVertical.Text != "")
                        //        {
                        //            string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                        //        }
                        //        SW.SWComSearch(string4, "Invoice", "a.ExportInvoiceNo", "a.ExportInvoiceDt", this, "where", " Export Invoice No", " Export Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }
                        //}

                        break;
                          case "Category":
                        if (CmbTally.Checked == true)
                        {
                            string string4 = "select distinct a.SubGroup,a.Category  from ViwTallyinvoice1 a,Tbl_customerht b where  a.CusCode=b.CustomerCode and a.BillDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "'  and a.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.BillNoSubStk=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.CusCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }
                            //if (TxtProdCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            //}

                            //if (TxtCatCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            //}
                            SW.SWComSearch(string4, "Category", "a.SubGroup", "a.Category", this, "where", "Category Code", "Category Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        else
                        {

                            string string4 = " select distinct a.SubGroup,a.SubGroupName from ViwInvoiceNewRpt a,tbl_customerht b Where b.CustomerCode=a.CustomerCode and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.InvoiceType='" + CmbInvType.Text + "'";
                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            }
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }

                            //if (TxtCatCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "C.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            //}
                            SW.SWComSearch(string4, "Category", "a.SubGroup", "a.SubGroupName", this, "where", "Category Code", "Category Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        break;
                          case "SalesType":
                        if (CmbTally.Checked == true)
                        {
                            string string4 = "select distinct a.SalesType  from ViwTallyinvoice1 a,tbl_customerht b where a.CusCode=b.CustomerCode and  a.BillDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "'  and a.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.BillNoSubStk=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.CusCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }

                            //if (TxtProdCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "PartCode=" + "'" + TxtProdCode.Text + "'";
                            //}

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SubGroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            SW.SWComSearch(string4, "SalesType", "a.SalesType", "", this, "where", "Sales Type", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        else
                        {

                            string string4 = "  select distinct a.SalesType  from ViwInvoiceNewRpt a,tbl_customerht b Where a.SalesType<>'' and b.CustomerCode=a.CustomerCode And  a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }
                            SW.SWComSearch(string4, "SalesType", "a.SalesType", "", this, "where", "Sales Type", " ", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;

                          case "ContractType":
                        if (CmbTally.Checked == true)
                        {
                            string string4 = "select distinct a.ContractType  from ViwTallyinvoice1 a,tbl_customerht b where  a.CusCode=b.CustomerCode and a.BillDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "'  and a.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.BillNoSubStk=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.CusCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtSalesType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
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
                                string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }
                            SW.SWComSearch(string4, "ContractType", "a.ContractType", "", this, "where", "Contract Type", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        }
                        else
                        {

                            string string4 = "  select distinct a.ContractType  from ViwInvoiceNewRpt a,tbl_customerht b  Where a.ContractType<>'' and b.CustomerCode=a.CustomerCode And a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.InvoiceType='" + CmbInvType.Text + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCatCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }
                            SW.SWComSearch(string4, "ContractType", "a.ContractType", "", this, "where", "Contract Type", " ", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;
                          case "Costcenter":

                        string string5 = "  select distinct a.CostCenter  from ViwInvoiceNewRpt a,tbl_customerht b  Where a.CostCenter<>'' and b.CustomerCode=a.CustomerCode And a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.accyear ='" + MdlAuto.StrAccYear + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }
                           if (TxtLocationCode.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                          if (CmbInvType.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.InvoiceType=" + "'" + CmbInvType.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            //if (TxtSalesType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.SalesType=" + "'" + TxtSalesType.Text + "'";
                            //}
                            if (TxtContractType.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCatCode.Text != "")
                            {
                                string5 = string5 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            if (TxtBussinessVertical.Text != "")
                            {
                                string5 = string5 + "and" + " " + "b.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                            }
                            SW.SWComSearch(string5, "Costcenter", "a.CostCenter", "", this, "where", "Cost Center Name", " ", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                          case "BussinessVertical":

                            string string6 = "  select distinct b.BusinessVertical  from ViwInvoiceNewRpt a,tbl_customerht b  Where  b.CustomerCode=a.CustomerCode And a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.accyear ='" + MdlAuto.StrAccYear + "'";

                            if (TxtInvoiceNo.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }
                            if (TxtLocationCode.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                            if (CmbInvType.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.InvoiceType=" + "'" + CmbInvType.Text + "'";
                            }

                            if (TxtCustCode.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                          
                            if (TxtContractType.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.ContractType=" + "'" + TxtContractType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            if (TxtCatCode.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.Subgroup=" + "'" + TxtCatCode.Text + "'";
                            }
                            if (TxtCostCenter.Text != "")
                            {
                                string6 = string6 + "and" + " " + "a.CostCenter=" + "'" + TxtCostCenter.Text + "'";
                            }

                            SW.SWComSearch(string6, "BussinessVertical", "b.BusinessVertical", "", this, "where", "Business Vertical", " ", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Costcenter":
                        TxtCostCenter.Text = FrmView.listvar;
                        break;
                    case "BussinessVertical":
                        TxtBussinessVertical.Text = FrmView.listvar;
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
            TxtBussinessVertical.Clear();
            TxtLocationName.Clear();
            TxtContractType.Clear();
            TxtBussinessVertical.Clear();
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
            //CmbInvType.Text = "Manufacturing";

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
        public void LoadReportCkb()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 43;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                String Approvepo2 = SW.SWGet_Name("NotSaleItem", "Tbl_SalesSettingScreen", "NotSaleItem", "Yes");
                if (Approvepo2 == "Yes")
                {
                    dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "NotDetailed", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, TxtBussinessVertical.Text);
                }
                else
                {
                    dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "DetailedCkb", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, TxtBussinessVertical.Text);
                }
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
                    GrdInv[0, 31] = "Weight Qty";
                    GrdInv[0, 32] = "Item Weight";
                    GrdInv[0, 33] = "HSN CODE";
                    GrdInv[0, 34] = "Remarks";
                    GrdInv[0, 35] = "Cost Center";
                    GrdInv[0, 36] = "Bussiness Vertical";
                    GrdInv[0, 37] = "Inv SlNo";
                    GrdInv[0, 38] = "DCNo";
                    GrdInv[0, 39] = "DCDate";
                    GrdInv[0, 40] = "CustDcNo";
                    GrdInv[0, 41] = "CustDcDate";
                    GrdInv[0, 42] = "Remarks";
                  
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
                    GrdInv.set_ColWidth(32, 200);
                    GrdInv.set_ColWidth(33, 200);
                    GrdInv.set_ColWidth(34, 200);
                    GrdInv.set_ColWidth(36, 100);
                    GrdInv.set_ColWidth(37, 100);

                    GrdInv.set_ColWidth(38, 200);
                    GrdInv.set_ColWidth(39, 200);
                    GrdInv.set_ColWidth(40, 100);
                    GrdInv.set_ColWidth(41, 100);
                    GrdInv.set_ColWidth(42, 200);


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
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["GstPer"];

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
                        GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["WeightQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["ItemWeight"].ToString();
                        GrdInv[GrdInv.Rows - 1, 33] = dtM.Rows[i]["TariffNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 34] = dtM.Rows[i]["Remarks"].ToString();
                        GrdInv[GrdInv.Rows - 1, 35] = dtM.Rows[i]["CostCenter"].ToString();
                        GrdInv[GrdInv.Rows - 1, 36] = dtM.Rows[i]["BusinessVertical"].ToString();
                        GrdInv[GrdInv.Rows - 1, 37] = dtM.Rows[i]["SerialNo"].ToString();

                        GrdInv[GrdInv.Rows - 1, 38] = dtM.Rows[i]["DCNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 39] = dtM.Rows[i]["DCDate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 40] = dtM.Rows[i]["CustDcNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 41] = dtM.Rows[i]["CustDcDate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 42] = dtM.Rows[i]["dcRemarks"].ToString();
                        j++;
                    }
                    if (CmbInvType.Text == "Labour")
                    {
                        GrdInv.set_ColHidden(38, false);
                        GrdInv.set_ColHidden(39, false);
                        GrdInv.set_ColHidden(40, false);
                        GrdInv.set_ColHidden(41, false);
                        GrdInv.set_ColHidden(42, false);
                    }
                    else
                    {
                        GrdInv.set_ColHidden(38, true);
                        GrdInv.set_ColHidden(39, true);
                        GrdInv.set_ColHidden(40, true);
                        GrdInv.set_ColHidden(41, true);
                        GrdInv.set_ColHidden(42, false);
                    }

                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 11; c < 33; c++)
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
        public void LoadReport1()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
               // GrdInv.Cols = 39;
                GrdInv.Cols = 22;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                // DataTable dtM1 = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                String Approvepo2 = SW.SWGet_Name("NotSaleItem", "Tbl_SalesSettingScreen", "NotSaleItem", "Yes");
                if (Approvepo2 == "Yes")
                {
                    {
                        dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "NotDetailed", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, TxtBussinessVertical.Text);
                    }
                }
                else
                {
                    if (MdlAuto.CompanyName.ToUpper().Contains("TEKNOVATE"))
                    {
                        dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, MdlAuto.CompanyName);
                    }
                    else
                    {
                        dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, TxtBussinessVertical.Text);
                    }
                }
               /* if (dtM.Rows.Count > 0)
                {
                    //GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    // GrdInv[0, 0] = "Voucher No";
                    // GrdInv[0, 1] = "Voucher Date";
                    // GrdInv[0, 2] = "Voucher Type";
                    // GrdInv[0, 3] = "Party Name";
                    // GrdInv[0, 4] = "Category";
                    // GrdInv[0, 5] = "Item Code";
                    // GrdInv[0, 6] = "PO No";
                    // GrdInv[0, 7] = "Po Date";
                    // GrdInv[0, 8] = "Customer OrderNo";
                    // GrdInv[0, 9] = "Customer PartNo";

                    // GrdInv[0, 10] = "Item Name";
                    // GrdInv[0, 11] = "Qty";
                    // GrdInv[0, 12] = "Basic Rate";
                    // GrdInv[0, 13] = "Amortisation Rate";
                    // GrdInv[0, 14] = "Sales Amount";
                    // GrdInv[0, 15] = "Amortisation Amount";
                    // GrdInv[0, 16] = "Packing Rate";
                    // GrdInv[0, 17] = "Packing";
                    //// GrdInv[0, 18] = "Cenvat";
                    // GrdInv[0, 18] = "Tax";
                    // GrdInv[0, 19] = "CGSTPer";
                    // GrdInv[0, 20] = "CGSTAmount";
                    // GrdInv[0, 21] = "SGSTPer";
                    // GrdInv[0, 22] = "SGSTAmount";
                    // GrdInv[0, 23] = "IGSTPer";
                    // GrdInv[0, 24] = "IGSTAmount";
                    // GrdInv[0, 25] = "UTGSTPer";
                    // GrdInv[0, 26] = "UTGSTAmount";
                    // //GrdInv[0, 12] = "SH Cess";
                    // GrdInv[0, 27] = "Freight Rate";
                    // //////GrdInv[0, 14] = "VAT 14.5%";
                    // //////GrdInv[0, 15] = "CST 1%";
                    // //////GrdInv[0, 16] = "CST 2%";
                    // GrdInv[0, 28] = "Freight Amount";
                    // GrdInv[0, 29] = "TCS Amount";
                    // GrdInv[0, 30] = "TotalAmount";
                    // GrdInv[0, 31] = "Weight Qty";
                    // GrdInv[0, 32] = "Item Weight";
                    // GrdInv[0, 33] = "HSN CODE";
                    // GrdInv[0, 34] = "Remarks";
                    // GrdInv[0, 35] = "Cost Center";
                    // GrdInv[0, 36] = "Bussiness Vertical";
                    // GrdInv[0, 37] = "Inv SlNo";




                    // //GrdInv[0, 27] = "CGSTPer";
                    // //GrdInv[0, 28] = "CGSTAmount";
                    // //GrdInv[0, 29] = "SGSTPer";

                    // //GrdInv[0, 30] = "SGSTAmount";
                    // //GrdInv[0, 31] = "IGSTPer";
                    // //GrdInv[0, 32] = "IGSTAmount";
                    // //GrdInv[0, 33] = "UTGSTPer";
                    // //GrdInv[0, 34] = "UTGSTAmount";
                    // //GrdInv[0, 35] = "Total Amount";
                    // //GrdInv[0, 36] = "Remarks";

                    // //GrdInv.OutlineCol = 0;
                    GrdInv[0, 0] = "SINO";
                    GrdInv[0, 1] = "Invoice No";
                    GrdInv[0, 2] = "Invoice Date";
                    GrdInv[0, 3] = "Invoice Type";
                    GrdInv[0, 4] = "Party Name";
                    GrdInv[0, 5] = "Category";
                    GrdInv[0, 6] = "Item Code";
                    GrdInv[0, 7] = "PO No";
                    GrdInv[0, 8] = "PO Date";
                    GrdInv[0, 9] = "Customer OrderNo";
                    GrdInv[0, 10] = "Customer PartNo";
                    GrdInv[0, 11] = "Item Name";
                    GrdInv[0, 12] = "Qty";
                    GrdInv[0, 13] = "Basic Rate";
                    GrdInv[0, 14] = "Amortisation Rate";
                    GrdInv[0, 15] = "Sales Amount";
                    GrdInv[0, 16] = "Amortisation Amount";
                    GrdInv[0, 17] = "Packing Rate";
                    GrdInv[0, 18] = "Packing";
                    GrdInv[0, 19] = "Tax";
                    GrdInv[0, 20] = "CGSTPer";
                    GrdInv[0, 21] = "CGSTAmount";
                    GrdInv[0, 22] = "SGSTPer";
                    GrdInv[0, 23] = "SGSTAmount";
                    GrdInv[0, 24] = "IGSTPer";
                    GrdInv[0, 25] = "IGSTAmount";
                    GrdInv[0, 26] = "UTGSTPer";
                    GrdInv[0, 27] = "UTGSTAmount";
                    GrdInv[0, 28] = "Freight Rate";
                    GrdInv[0, 29] = "Freight Amount";
                    GrdInv[0, 30] = "TCS Amount";
                    GrdInv[0, 31] = "TotalAmount";
                    GrdInv[0, 32] = "Weight Qty";
                    GrdInv[0, 33] = "Item Weight";
                    GrdInv[0, 34] = "HSN CODE";
                    GrdInv[0, 35] = "Remarks";
                    GrdInv[0, 36] = "Cost Center";
                    GrdInv[0, 37] = "Bussiness Vertical";
                    GrdInv[0, 38] = "Inv SlNo";

                    GrdInv.set_ColWidth(0, 50);   // SINo
                    GrdInv.set_ColWidth(1, 200);   // Invoice No
                    GrdInv.set_ColWidth(2, 150);   // Invoice Date
                    GrdInv.set_ColWidth(3, 200);   // Invoice Type
                    GrdInv.set_ColWidth(4, 150);   // Party Name
                    GrdInv.set_ColWidth(5, 150);   // Category
                    GrdInv.set_ColWidth(6, 150);   // Item Code
                    GrdInv.set_ColWidth(7, 100);   // PO No
                    GrdInv.set_ColWidth(8, 100);   // PO Date
                    GrdInv.set_ColWidth(9, 100);   // Customer OrderNo
                    GrdInv.set_ColWidth(10, 100);  // Customer PartNo
                    GrdInv.set_ColWidth(11, 100);  // Item Name
                    GrdInv.set_ColWidth(12, 100);  // Qty
                    GrdInv.set_ColWidth(13, 150);  // Basic Rate
                    GrdInv.set_ColWidth(14, 100);  // Amortisation Rate
                    GrdInv.set_ColWidth(15, 150);  // Sales Amount
                    GrdInv.set_ColWidth(16, 100);  // Amortisation Amount
                    GrdInv.set_ColWidth(17, 100);  // Packing Rate
                    GrdInv.set_ColWidth(18, 100);  // Packing
                    GrdInv.set_ColWidth(19, 100);  // Tax
                    GrdInv.set_ColWidth(20, 100);  // CGSTPer
                    GrdInv.set_ColWidth(21, 100);  // CGSTAmount
                    GrdInv.set_ColWidth(22, 100);  // SGSTPer
                    GrdInv.set_ColWidth(23, 100);  // SGSTAmount
                    GrdInv.set_ColWidth(24, 100);  // IGSTPer
                    GrdInv.set_ColWidth(25, 100);  // IGSTAmount
                    GrdInv.set_ColWidth(26, 100);  // UTGSTPer
                    GrdInv.set_ColWidth(27, 100);  // UTGSTAmount
                    GrdInv.set_ColWidth(28, 200);  // Freight Rate
                    GrdInv.set_ColWidth(29, 200);  // Freight Amount
                    GrdInv.set_ColWidth(30, 200);  // TCS Amount
                    GrdInv.set_ColWidth(31, 200);  // TotalAmount
                    GrdInv.set_ColWidth(32, 200);  // Weight Qty
                    GrdInv.set_ColWidth(33, 200);  // Item Weight
                    GrdInv.set_ColWidth(34, 200);  // HSN Code
                    GrdInv.set_ColWidth(35, 150);  // Remarks (missing in your code, added)
                    GrdInv.set_ColWidth(36, 100);  // Cost Center
                    GrdInv.set_ColWidth(37, 100);  // Business Vertical
                    GrdInv.set_ColWidth(38, 100);  // Inv SlNo



                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        // GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["InvoiceNo"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        // GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["InvoiceType"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerName"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["SubGroupName"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartCode"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PONo"].ToString();
                        // if (Convert.ToString(dtM.Rows[i]["PODate"]) == "")
                        // {
                        //     GrdInv[GrdInv.Rows - 1, 7] = "";
                        // }
                        // else
                        // {
                        //     GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDateTime(dtM.Rows[i]["PODate"]).ToString("dd/MM/yyyy");
                        // }
                        // GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["CustomerPONo"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["PartName"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Qty"];
                        // GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["BasicRate"];
                        // GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["AmorRate"];
                        // GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["Amount"];
                        // GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["AmorAmount"];
                        // GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["PackPer"];
                        // GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["PackAmt"];
                        // GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["GstPer"];

                        // GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["EDPer"];
                        // GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["EDAmt"];

                        // GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["TaxPer"];
                        // GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["TaxAmt"];


                        // GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["SerTaxPer"];
                        // GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["SerTaxAmt"];

                        // GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["SBcessPer"];
                        // GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["SBcessAmount"];
                        // GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["Forwardingper"];
                        // GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["ForwardingAmt"];

                        // //if ((Convert.ToDouble(dtM.Rows[i]["TCS"])) == "")
                        // //{
                        // //    GrdInv[GrdInv.Rows - 1, 29] = 0.0;
                        // //}
                        // //else
                        // //{

                        // GrdInv[GrdInv.Rows - 1, 29] = dtM.Rows[i]["TCS"];
                        //// GrdInv[GrdInv.Rows - 1, 29] = dtM.Rows[i]["TCS"]; 

                        // //}

                        // //GrdInv[0, 27] = dtM.Rows[i]["SerTaxAmt"];
                        // ////GrdInv[0, 14] = "VAT 14.5%";
                        // ////GrdInv[0, 15] = "CST 1%";
                        // ////GrdInv[0, 16] = "CST 2%";
                        // //GrdInv[0, 28] = dtM.Rows[i]["SerTaxAmt"];


                        // GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["TotalAmount"];
                        // GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["WeightQty"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["ItemWeight"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 33] = dtM.Rows[i]["TariffNo"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 34] = dtM.Rows[i]["Remarks"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 35] = dtM.Rows[i]["CostCenter"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 36] = dtM.Rows[i]["BusinessVertical"].ToString();
                        // GrdInv[GrdInv.Rows - 1, 37] = dtM.Rows[i]["SerialNo"].ToString();
                        // 0
                        GrdInv[GrdInv.Rows - 1, 0] = i + 1;

                        // 1
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["InvoiceNo"].ToString();

                        // 2
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");

                        // 3
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["InvoiceType"].ToString();

                        // 4
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();

                        // 5
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["SubGroupName"].ToString();

                        // 6
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartCode"].ToString();

                        // 7
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["PONo"].ToString();

                        // 8
                        if (Convert.ToString(dtM.Rows[i]["PODate"]) == "")
                            GrdInv[GrdInv.Rows - 1, 8] = "";
                        else
                            GrdInv[GrdInv.Rows - 1, 8] = Convert.ToDateTime(dtM.Rows[i]["PODate"]).ToString("dd/MM/yyyy");

                        // 9
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["CustomerPONo"].ToString();

                        // 10
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["CustomerPartNo"].ToString();

                        // 11
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["PartName"].ToString();

                        // 12
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Qty"];

                        // 13
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["BasicRate"];

                        // 14
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["AmorRate"];

                        // 15
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["Amount"];

                        // 16
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["AmorAmount"];

                        // 17
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["PackPer"];

                        // 18
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["PackAmt"];

                        // 19
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["GstPer"];

                        // 20
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["EDPer"];

                        // 21
                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["EDAmt"];

                        // 22
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["TaxPer"];

                        // 23
                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["TaxAmt"];

                        // 24
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["SerTaxPer"];

                        // 25
                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["SerTaxAmt"];

                        // 26
                        GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["SBcessPer"];

                        // 27
                        GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["SBcessAmount"];

                        // 28
                        GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["Forwardingper"];

                        // 29
                        GrdInv[GrdInv.Rows - 1, 29] = dtM.Rows[i]["ForwardingAmt"];

                        // 30
                        GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["TCS"];

                        // 31
                        GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["TotalAmount"];

                        // 32
                        GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["WeightQty"].ToString();

                        // 33
                        GrdInv[GrdInv.Rows - 1, 33] = dtM.Rows[i]["ItemWeight"].ToString();

                        // 34
                        GrdInv[GrdInv.Rows - 1, 34] = dtM.Rows[i]["TariffNo"].ToString();

                        // 35
                        GrdInv[GrdInv.Rows - 1, 35] = dtM.Rows[i]["Remarks"].ToString();

                        // 36
                        GrdInv[GrdInv.Rows - 1, 36] = dtM.Rows[i]["CostCenter"].ToString();

                        // 37
                        GrdInv[GrdInv.Rows - 1, 37] = dtM.Rows[i]["BusinessVertical"].ToString();

                        // 38
                        GrdInv[GrdInv.Rows - 1, 38] = dtM.Rows[i]["SerialNo"].ToString();


                        j++;
                    }
                    GrdInv.set_MergeCol(30, true);
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 12; c < 34; c++)
                    {
                        GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }*/

              /*     if (dtM.Rows.Count > 0)
                   {
                       GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                       GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                       GrdInv.AllowDragging = AllowDraggingEnum.Both;
                       GrdInv.AllowFreezing = AllowFreezingEnum.Both;


                       GrdInv[0, 0] = "SINO";
                       GrdInv[0, 1] = "INVOICE NO";
                       GrdInv[0, 2] = "INVOICE DATE";
                       GrdInv[0, 3] = "TYPE";
                       GrdInv[0, 4] = "PART NO";
                       GrdInv[0, 5] = "PART DESC";
                       GrdInv[0, 6] = "HSN CODE";
                       GrdInv[0, 7] = "CUST CODE";
                       GrdInv[0, 8] = "CUST NAME";
                       GrdInv[0, 9] = "QTY";
                       GrdInv[0, 10] = "UNIT RATE";
                       GrdInv[0, 11] = "TOOL RATE";
                       GrdInv[0, 12] = "PACKING";
                       GrdInv[0, 13] = "TRANSPORT";
                       GrdInv[0, 14] = "VALUE";
                       GrdInv[0, 15] = "CGST";
                       GrdInv[0, 16] = "SGST";
                       GrdInv[0, 17] = "IGST";
                       GrdInv[0, 18] = "VALUE AFTER GST";
                       GrdInv[0, 19] = "TCS TAX";
                       GrdInv[0, 20] = "RAND TOTAL";

                       GrdInv.set_ColWidth(0, 50);   
                       GrdInv.set_ColWidth(1, 200);   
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

                       int j = 0;
                       for (int i = 0; i < dtM.Rows.Count; i++)
                       {
                           // 0
                           GrdInv[GrdInv.Rows - 1, 0] = i + 1;

                           // 1
                           GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["InvoiceNo"].ToString();

                           // 2
                           GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");

                           // 3
                           GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["InvoiceType"].ToString();

                           // 4
                           GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerPartNo"].ToString();

                           // 5
                           GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartName"].ToString();

                           // 6
                           GrdInv[GrdInv.Rows - 1, 6] =  dtM.Rows[i]["TariffNo"].ToString();

                           // 7
                           GrdInv[GrdInv.Rows - 1, 7] = SW.SWGet_Name("CustomerCode","Tbl_InvoiceHd1","InvoiceNo",dtM.Rows[i]["InvoiceNo"].ToString())  ;

                           // 8
                           GrdInv[GrdInv.Rows - 1, 8] = SW.SWGet_Name("CustomerName", "Tbl_InvoiceHd1", "InvoiceNo", dtM.Rows[i]["InvoiceNo"].ToString());

                           // 9
                           GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["Qty"].ToString();

                           // 10
                           GrdInv[GrdInv.Rows - 1, 10] =  dtM.Rows[i]["BasicRate"].ToString();

                           // 11
                           GrdInv[GrdInv.Rows - 1, 11] = "0.0";

                           // 12
                           GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["PackAmt"];

                           // 13
                           GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["ForwardingAmt"].ToString() ;

                           // 14
                           decimal amount        = Convert.ToDecimal(dtM.Rows[i]["Amount"]);
                          decimal packAmt       = Convert.ToDecimal(dtM.Rows[i]["PackAmt"]);
                          decimal forwardingAmt = Convert.ToDecimal(dtM.Rows[i]["ForwardingAmt"]);

                           GrdInv[GrdInv.Rows - 1, 14] = amount + packAmt + forwardingAmt;

                        
                           // 15
                           GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["EDAmt"];

                           // 16
                           GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["TaxAmt"];

                           // 17
                           GrdInv[GrdInv.Rows - 1, 17] =  dtM.Rows[i]["SerTaxAmt"];

                           // 18
                           GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["TotalAmount"];

                           // 19
                           GrdInv[GrdInv.Rows - 1, 19] =  dtM.Rows[i]["TCS"].ToString();

                           // 20
                           GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["TariffNo"].ToString();
                           j++;
                       }
                       GrdInv.set_MergeCol(20, true);
                       GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                       GrdInv.Subtotal(AggregateEnum.Clear);
                       for (int c = 9; c < 20; c++)
                       {
                           GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                           GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                       }*/


                if (dtM.Rows.Count > 0)
                {
                    //GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "SINO";
                    GrdInv[0, 1] = "INVOICE NO";
                    GrdInv[0, 2] = "INVOICE DATE";
                    GrdInv[0, 3] = "TYPE";
                    GrdInv[0, 4] = "PART NO";
                    GrdInv[0, 5] = "PART DESC";
                    GrdInv[0, 6] = "HSN CODE";
                    GrdInv[0, 7] = "CUST CODE";
                    GrdInv[0, 8] = "CUST NAME";
                    GrdInv[0, 9] = "QTY";
                    GrdInv[0, 10] = "UNIT RATE";
                    GrdInv[0, 11] = "Amortisation Rate";//"TOOL RATE";
                    GrdInv[0, 12] = "Amortisation Amount";
                    GrdInv[0, 13] = "PACKING";
                    GrdInv[0, 14] = "TRANSPORT";
                    GrdInv[0, 15] = "VALUE";
                    GrdInv[0, 16] = "CGST";
                    GrdInv[0, 17] = "SGST";
                    GrdInv[0, 18] = "IGST";
                    GrdInv[0, 19] = "VALUE AFTER GST";
                    GrdInv[0, 20] = "TCS TAX";
                    GrdInv[0, 21] = "GRAND TOTAL";

                    GrdInv.set_ColWidth(0, 50);
                    GrdInv.set_ColWidth(1, 200);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 150);
                    GrdInv.set_ColWidth(5, 250);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 250);
                    GrdInv.set_ColWidth(9, 150);
                    GrdInv.set_ColWidth(10, 150);
                    GrdInv.set_ColWidth(11, 150);
                    GrdInv.set_ColWidth(12, 150);
                    GrdInv.set_ColWidth(13, 150);
                    GrdInv.set_ColWidth(14, 150);
                    GrdInv.set_ColWidth(15, 150);
                    GrdInv.set_ColWidth(16, 150);
                    GrdInv.set_ColWidth(17, 150);
                    GrdInv.set_ColWidth(18, 150);
                    GrdInv.set_ColWidth(19, 150);
                    GrdInv.set_ColWidth(20, 150);
                    GrdInv.set_ColWidth(21, 150);



                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        // 0
                        GrdInv[GrdInv.Rows - 1, 0] = i + 1;

                        // 1
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["InvoiceNo"].ToString();

                        // 2
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");

                        // 3
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["InvoiceType"].ToString();

                        // 4
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerPartNo"].ToString();

                        // 5
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartName"].ToString();

                        // 6
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["TariffNo"].ToString();

                        // 7
                        GrdInv[GrdInv.Rows - 1, 7] = SW.SWGet_Name("CustomerCode", "Tbl_InvoiceHd1", "InvoiceNo", dtM.Rows[i]["InvoiceNo"].ToString());

                        // 8
                        GrdInv[GrdInv.Rows - 1, 8] = SW.SWGet_Name("CustomerName", "Tbl_InvoiceHd1", "InvoiceNo", dtM.Rows[i]["InvoiceNo"].ToString());

                        // 9
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDecimal(dtM.Rows[i]["Qty"]);

                        // 10
                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDecimal(dtM.Rows[i]["BasicRate"]);

                        // 11
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDecimal(dtM.Rows[i]["AmorRate"]);//SW.SWGet_Name("AmorAmount", "Tbl_Invoicedt1", "InvoiceNo", dtM.Rows[i]["InvoiceNo"].ToString());
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDecimal(dtM.Rows[i]["AmorAmount"]);//SW.SWGet_Name("AmorAmount", "Tbl_Invoicedt1", "InvoiceNo", dtM.Rows[i]["InvoiceNo"].ToString());

                        // 13
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDecimal(dtM.Rows[i]["PackAmt"]);

                        // 14
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDecimal(dtM.Rows[i]["ForwardingAmt"]);

                        // 15
                        decimal amount = Convert.ToDecimal(dtM.Rows[i]["Amount"]);
                        decimal packAmt = Convert.ToDecimal(dtM.Rows[i]["PackAmt"]);
                        decimal forwardingAmt = Convert.ToDecimal(dtM.Rows[i]["ForwardingAmt"]);

                        GrdInv[GrdInv.Rows - 1, 15] = amount + packAmt + forwardingAmt;


                        // 16
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDecimal(dtM.Rows[i]["EDAmt"]);

                        // 17
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDecimal(dtM.Rows[i]["TaxAmt"]);

                        // 18
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDecimal(dtM.Rows[i]["SerTaxAmt"]);

                        // 19
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDecimal(dtM.Rows[i]["TotalAmount1"]);

                        // 21
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDecimal(dtM.Rows[i]["TCS"]);

                        // 22
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDecimal(dtM.Rows[i]["TotalAmount1"]);//SW.SWGet_Name("RoundAmount", "Tbl_InvoiceHd1", "InvoiceNo", dtM.Rows[i]["InvoiceNo"].ToString());
                        j++;
                    }
                   // GrdInv.set_MergeCol(20, true);
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 9; c < 22; c++)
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
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text,"","");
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


            //try
            //{
            //    DtTally.Rows.Clear();
            //    GrdInv.Rows = 1;
            //    GrdInv.Cols = 0;
            //    GrdInv.Cols = 28;
            //    GrdInv.FixedRows = 1;
            //    GrdInv.FixedCols = 1;
            //    DataTable dtL1 = new DataTable();
            //    DataTable dtL2 = new DataTable();
            //    dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, "");
            //    if (dtL1.Rows.Count > 0)
            //    {
            //        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            //        GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
            //        GrdInv.AllowDragging = AllowDraggingEnum.Both;
            //        GrdInv.AllowFreezing = AllowFreezingEnum.Both;
            //        //GrdInv.DataSource = DtTally;
            //        SW.SWRowHeaderNoComp(GrdInv);
            //        GrdInv.AutoSizeCols();
            //        GrdInv[0, 0] = "Bill No";
            //        GrdInv[0, 1] = "Bill Date";
            //        GrdInv[0, 2] = "Customer Code";
            //        GrdInv[0, 3] = "Customer Name";
            //        GrdInv[0, 4] = "Amount";
            //        GrdInv[0, 5] = "Packing & Forwarding Amount";
            //        GrdInv[0, 6] = "Freight Charges";
            //        GrdInv[0, 7] = "Discount Amount";
            //        GrdInv[0, 8] = "Sub Total";
            //        GrdInv[0, 9] = "Tax Per";
            //        GrdInv[0, 10] = "CGST(9%)";
            //        GrdInv[0, 11] = "CGST(14%)";
            //        GrdInv[0, 12] = "SGST(9%)";
            //        GrdInv[0, 13] = "SGST(14%)";
            //        GrdInv[0, 14] = "IGST(18%)";
            //        GrdInv[0, 15] = "IGST(28%)";
            //        GrdInv[0, 16] = "UTGST(%)";
            //        GrdInv[0, 17] = "CGST(9%) Amount";
            //        GrdInv[0, 18] = "CGST (14%)Amount";
            //        GrdInv[0, 19] = "SGST (9%)Amount";
            //        GrdInv[0, 20] = "SGST (14%) Amount";
            //        GrdInv[0, 21] = "IGST (18%)Amount";
            //        GrdInv[0, 22] = "IGST (28%)Amount";
            //        GrdInv[0, 23] = "UTGST Amount";
            //        GrdInv[0, 24] = "Tax Total";
            //        GrdInv[0, 25] = "TCS ON SALES";
            //        GrdInv[0, 26] = "Gross Total";
            //     //   GrdInv[0, 27] = "PartCode";
            //        GrdInv[0, 27] = "Total Qty";



            //        //GrdInv.OutlineCol = 0;
            //        GrdInv.set_ColWidth(0, 200);
            //        GrdInv.set_ColWidth(1, 200);
            //        GrdInv.set_ColWidth(2, 150);
            //        GrdInv.set_ColWidth(3, 200);
            //        GrdInv.set_ColWidth(4, 150);
            //        GrdInv.set_ColWidth(5, 150);
            //        GrdInv.set_ColWidth(6, 150);
            //        GrdInv.set_ColWidth(7, 150);
            //        GrdInv.set_ColWidth(8, 150);
            //        GrdInv.set_ColWidth(9, 150);
            //        GrdInv.set_ColWidth(10, 150);
            //        GrdInv.set_ColWidth(11, 150);
            //        GrdInv.set_ColWidth(12, 150);
            //        GrdInv.set_ColWidth(13, 150);
            //        GrdInv.set_ColWidth(14, 150);
            //        GrdInv.set_ColWidth(15, 150);
            //        GrdInv.set_ColWidth(16, 150);
            //        GrdInv.set_ColWidth(17, 150);
            //        GrdInv.set_ColWidth(18, 150);
            //        GrdInv.set_ColWidth(19, 150);
            //        GrdInv.set_ColWidth(20, 150);
            //        GrdInv.set_ColWidth(21, 150);
            //        GrdInv.set_ColWidth(22, 150);
            //        GrdInv.set_ColWidth(23, 150);
            //        GrdInv.set_ColWidth(24, 150);
            //        GrdInv.set_ColWidth(25, 150);
            //        GrdInv.set_ColWidth(26, 150);
            //        GrdInv.set_ColWidth(27, 150);
            //     //   GrdInv.set_ColWidth(28, 150);


            //        int j = 0;
            //        for (int i = 0; i < dtL1.Rows.Count; i++)
            //        {
            //            GrdInv.Rows = GrdInv.Rows + 1;
            //            GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["BillNo"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
            //            GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["CustomerCode"].ToString(); ;
            //            GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustomerName"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Amount"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["PackForwardAmt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["FreightAmt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["DiscountAmount"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["SubTotal"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["GstPer"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["CGST9"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["CGST14"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["SGST9"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 13] = dtL1.Rows[i]["SGST14"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 14] = dtL1.Rows[i]["IGST18"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["IGST28"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["UTGST"].ToString(); ;
            //            GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["CGST9Amt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 18] = dtL1.Rows[i]["CGST14Amt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 19] = dtL1.Rows[i]["SGST9Amt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 20] = dtL1.Rows[i]["SGST14Amt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 21] = dtL1.Rows[i]["IGST18Amt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 22] = dtL1.Rows[i]["IGST28Amt"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 23] = dtL1.Rows[i]["UTGSTAmount"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 24] = dtL1.Rows[i]["TaxTotal"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 25] = dtL1.Rows[i]["TcsOnSales"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 26] = dtL1.Rows[i]["GrossTotal"].ToString();
            //            GrdInv[GrdInv.Rows - 1, 27] = dtL1.Rows[i]["TotalQty"].ToString();
            //         //   GrdInv[GrdInv.Rows - 1, 28] = dtL1.Rows[i]["TotalQty"].ToString();




            //            //double a = 0.00;
            //            //double b = 0.00;
            //            //double c = 0.00;
            //            //a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
            //            //GrdInv[GrdInv.Rows - 1, 21] = Math.Round(a, 2).ToString("F2");
            //            //GrdInv[GrdInv.Rows - 1, 22] = a;
            //            j++;
            //        }
            //        GrdInv.Subtotal(AggregateEnum.Clear);
            //        for (int c = 3; c <= 27; c++)
            //        {
            //            GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
            //            GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
            //        }
            //    }
            //}

            try
            {
                if (MdlAuto.CompanyName == "MODERN GENERAL INDUSTRIES")
                {

                    if (CmbInvType.Text == "Supplementary")
                    {


                        DtTally.Rows.Clear();
                        GrdInv.Rows = 1;
                        GrdInv.Cols = 0;
                        GrdInv.Cols = 28;
                        GrdInv.FixedRows = 1;
                        GrdInv.FixedCols = 1;
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallySuppReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, "");
                        if (dtL1.Rows.Count > 0)
                        {
                            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdInv.AllowDragging = AllowDraggingEnum.Both;
                            GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                            //GrdInv.DataSource = DtTally;
                            SW.SWRowHeaderNoComp(GrdInv);
                            GrdInv.AutoSizeCols();
                            GrdInv[0, 0] = "Bill No";
                            GrdInv[0, 1] = "Bill Date";
                            GrdInv[0, 2] = "Customer Code";
                            GrdInv[0, 3] = "Customer Name";
                            GrdInv[0, 4] = "Amount";
                            GrdInv[0, 5] = "Packing & Forwarding Amount";
                            GrdInv[0, 6] = "Freight Charges";
                            GrdInv[0, 7] = "Discount Amount";
                            GrdInv[0, 8] = "Sub Total";
                            GrdInv[0, 9] = "Tax Per";
                            GrdInv[0, 10] = "CGST(9%)";
                            GrdInv[0, 11] = "CGST(14%)";
                            GrdInv[0, 12] = "SGST(9%)";
                            GrdInv[0, 13] = "SGST(14%)";
                            GrdInv[0, 14] = "IGST(18%)";
                            GrdInv[0, 15] = "IGST(28%)";
                            GrdInv[0, 16] = "UTGST(%)";
                            GrdInv[0, 17] = "CGST(9%) Amount";
                            GrdInv[0, 18] = "CGST (14%)Amount";
                            GrdInv[0, 19] = "SGST (9%)Amount";
                            GrdInv[0, 20] = "SGST (14%) Amount";
                            GrdInv[0, 21] = "IGST (18%)Amount";
                            GrdInv[0, 22] = "IGST (28%)Amount";
                            GrdInv[0, 23] = "UTGST Amount";
                            GrdInv[0, 24] = "Tax Total";
                            GrdInv[0, 25] = "TCS ON SALES";
                            GrdInv[0, 26] = "Gross Total";
                            GrdInv[0, 27] = "Total Qty";
                            // GrdInv[0, 28] = "Total Qty";



                            //GrdInv.OutlineCol = 0;
                            GrdInv.set_ColWidth(0, 200);
                            GrdInv.set_ColWidth(1, 200);
                            GrdInv.set_ColWidth(2, 150);
                            GrdInv.set_ColWidth(3, 200);
                            GrdInv.set_ColWidth(4, 150);
                            GrdInv.set_ColWidth(5, 150);
                            GrdInv.set_ColWidth(6, 150);
                            GrdInv.set_ColWidth(7, 150);
                            GrdInv.set_ColWidth(8, 150);
                            GrdInv.set_ColWidth(9, 150);
                            GrdInv.set_ColWidth(10, 150);
                            GrdInv.set_ColWidth(11, 150);
                            GrdInv.set_ColWidth(12, 150);
                            GrdInv.set_ColWidth(13, 150);
                            GrdInv.set_ColWidth(14, 150);
                            GrdInv.set_ColWidth(15, 150);
                            GrdInv.set_ColWidth(16, 150);
                            GrdInv.set_ColWidth(17, 150);
                            GrdInv.set_ColWidth(18, 150);
                            GrdInv.set_ColWidth(19, 150);
                            GrdInv.set_ColWidth(20, 150);
                            GrdInv.set_ColWidth(21, 150);
                            GrdInv.set_ColWidth(22, 150);
                            GrdInv.set_ColWidth(23, 150);
                            GrdInv.set_ColWidth(24, 150);
                            GrdInv.set_ColWidth(25, 150);
                            GrdInv.set_ColWidth(26, 150);
                            GrdInv.set_ColWidth(27, 150);
                            //   GrdInv.set_ColWidth(28, 150);


                            int j = 0;
                            for (int i = 0; i < dtL1.Rows.Count; i++)
                            {
                                GrdInv.Rows = GrdInv.Rows + 1;
                                GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["BillNo"].ToString();
                                GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["CustomerCode"].ToString(); ;
                                GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustomerName"].ToString();
                                GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Amount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["PackForwardAmt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["FreightAmt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["DiscountAmount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["SubTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["GstPer"].ToString();
                                GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["CGST9"].ToString();
                                GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["CGST14"].ToString();
                                GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["SGST9"].ToString();
                                GrdInv[GrdInv.Rows - 1, 13] = dtL1.Rows[i]["SGST14"].ToString();
                                GrdInv[GrdInv.Rows - 1, 14] = dtL1.Rows[i]["IGST18"].ToString();
                                GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["IGST28"].ToString();
                                GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["UTGST"].ToString(); ;
                                GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["CGST9Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 18] = dtL1.Rows[i]["CGST14Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 19] = dtL1.Rows[i]["SGST9Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 20] = dtL1.Rows[i]["SGST14Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 21] = dtL1.Rows[i]["IGST18Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 22] = dtL1.Rows[i]["IGST28Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 23] = dtL1.Rows[i]["UTGSTAmount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 24] = dtL1.Rows[i]["TaxTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 25] = dtL1.Rows[i]["TcsOnSales"].ToString();
                                GrdInv[GrdInv.Rows - 1, 26] = dtL1.Rows[i]["GrossTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 27] = dtL1.Rows[i]["TotalQty"].ToString();

                                j++;
                            }
                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 3; c <= 27; c++)
                            {
                                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                            }
                        }
                    }



                    else if (CmbInvType.Text == "Credit Note")

                    {
                        DtTally.Rows.Clear();
                        GrdInv.Rows = 1;
                        GrdInv.Cols = 0;
                        GrdInv.Cols = 28;
                        GrdInv.FixedRows = 1;
                        GrdInv.FixedCols = 1;
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Tallycreditnote", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, "");
                        if (dtL1.Rows.Count > 0)
                        {
                            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdInv.AllowDragging = AllowDraggingEnum.Both;
                            GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                            //GrdInv.DataSource = DtTally;
                            SW.SWRowHeaderNoComp(GrdInv);
                            GrdInv.AutoSizeCols();
                            GrdInv[0, 0] = "Bill No";
                            GrdInv[0, 1] = "Bill Date";
                            GrdInv[0, 2] = "Customer Code";
                            GrdInv[0, 3] = "Customer Name";
                            GrdInv[0, 4] = "Amount";
                            GrdInv[0, 5] = "Packing & Forwarding Amount";
                            GrdInv[0, 6] = "Freight Charges";
                            GrdInv[0, 7] = "Discount Amount";
                            GrdInv[0, 8] = "Sub Total";
                            GrdInv[0, 9] = "Tax Per";
                            GrdInv[0, 10] = "CGST(9%)";
                            GrdInv[0, 11] = "CGST(14%)";
                            GrdInv[0, 12] = "SGST(9%)";
                            GrdInv[0, 13] = "SGST(14%)";
                            GrdInv[0, 14] = "IGST(18%)";
                            GrdInv[0, 15] = "IGST(28%)";
                            GrdInv[0, 16] = "UTGST(%)";
                            GrdInv[0, 17] = "CGST(9%) Amount";
                            GrdInv[0, 18] = "CGST (14%)Amount";
                            GrdInv[0, 19] = "SGST (9%)Amount";
                            GrdInv[0, 20] = "SGST (14%) Amount";
                            GrdInv[0, 21] = "IGST (18%)Amount";
                            GrdInv[0, 22] = "IGST (28%)Amount";
                            GrdInv[0, 23] = "UTGST Amount";
                            GrdInv[0, 24] = "Tax Total";
                            GrdInv[0, 25] = "TCS ON SALES";
                            GrdInv[0, 26] = "Gross Total";
                            GrdInv[0, 27] = "Total Qty";
                            // GrdInv[0, 28] = "Total Qty";



                            //GrdInv.OutlineCol = 0;
                            GrdInv.set_ColWidth(0, 200);
                            GrdInv.set_ColWidth(1, 200);
                            GrdInv.set_ColWidth(2, 150);
                            GrdInv.set_ColWidth(3, 200);
                            GrdInv.set_ColWidth(4, 150);
                            GrdInv.set_ColWidth(5, 150);
                            GrdInv.set_ColWidth(6, 150);
                            GrdInv.set_ColWidth(7, 150);
                            GrdInv.set_ColWidth(8, 150);
                            GrdInv.set_ColWidth(9, 150);
                            GrdInv.set_ColWidth(10, 150);
                            GrdInv.set_ColWidth(11, 150);
                            GrdInv.set_ColWidth(12, 150);
                            GrdInv.set_ColWidth(13, 150);
                            GrdInv.set_ColWidth(14, 150);
                            GrdInv.set_ColWidth(15, 150);
                            GrdInv.set_ColWidth(16, 150);
                            GrdInv.set_ColWidth(17, 150);
                            GrdInv.set_ColWidth(18, 150);
                            GrdInv.set_ColWidth(19, 150);
                            GrdInv.set_ColWidth(20, 150);
                            GrdInv.set_ColWidth(21, 150);
                            GrdInv.set_ColWidth(22, 150);
                            GrdInv.set_ColWidth(23, 150);
                            GrdInv.set_ColWidth(24, 150);
                            GrdInv.set_ColWidth(25, 150);
                            GrdInv.set_ColWidth(26, 150);
                            GrdInv.set_ColWidth(27, 150);
                            //   GrdInv.set_ColWidth(28, 150);


                            int j = 0;
                            for (int i = 0; i < dtL1.Rows.Count; i++)
                            {
                                GrdInv.Rows = GrdInv.Rows + 1;
                                GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["BillNo"].ToString();
                                GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["CustomerCode"].ToString(); ;
                                GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustomerName"].ToString();
                                GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Amount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["PackForwardAmt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["FreightAmt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["DiscountAmount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["SubTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["GstPer"].ToString();
                                GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["CGST9"].ToString();
                                GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["CGST14"].ToString();
                                GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["SGST9"].ToString();
                                GrdInv[GrdInv.Rows - 1, 13] = dtL1.Rows[i]["SGST14"].ToString();
                                GrdInv[GrdInv.Rows - 1, 14] = dtL1.Rows[i]["IGST18"].ToString();
                                GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["IGST28"].ToString();
                                GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["UTGST"].ToString(); ;
                                GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["CGST9Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 18] = dtL1.Rows[i]["CGST14Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 19] = dtL1.Rows[i]["SGST9Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 20] = dtL1.Rows[i]["SGST14Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 21] = dtL1.Rows[i]["IGST18Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 22] = dtL1.Rows[i]["IGST28Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 23] = dtL1.Rows[i]["UTGSTAmount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 24] = dtL1.Rows[i]["TaxTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 25] = dtL1.Rows[i]["TcsOnSales"].ToString();
                                GrdInv[GrdInv.Rows - 1, 26] = dtL1.Rows[i]["GrossTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 27] = dtL1.Rows[i]["TotalQty"].ToString();

                                j++;
                            }
                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 3; c <= 27; c++)
                            {
                                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                            }
                        }
                    }
                    else
                    {

                        DtTally.Rows.Clear();
                        GrdInv.Rows = 1;
                        GrdInv.Cols = 0;
                        GrdInv.Cols = 28;
                        GrdInv.FixedRows = 1;
                        GrdInv.FixedCols = 1;
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, "");
                        if (dtL1.Rows.Count > 0)
                        {
                            GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdInv.AllowDragging = AllowDraggingEnum.Both;
                            GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                            //GrdInv.DataSource = DtTally;
                            SW.SWRowHeaderNoComp(GrdInv);
                            GrdInv.AutoSizeCols();
                            GrdInv[0, 0] = "Bill No";
                            GrdInv[0, 1] = "Bill Date";
                            GrdInv[0, 2] = "Customer Code";
                            GrdInv[0, 3] = "Customer Name";
                            GrdInv[0, 4] = "Amount";
                            GrdInv[0, 5] = "Packing & Forwarding Amount";
                            GrdInv[0, 6] = "Freight Charges";
                            GrdInv[0, 7] = "Discount Amount";
                            GrdInv[0, 8] = "Sub Total";
                            GrdInv[0, 9] = "Tax Per";
                            GrdInv[0, 10] = "CGST(9%)";
                            GrdInv[0, 11] = "CGST(14%)";
                            GrdInv[0, 12] = "SGST(9%)";
                            GrdInv[0, 13] = "SGST(14%)";
                            GrdInv[0, 14] = "IGST(18%)";
                            GrdInv[0, 15] = "IGST(28%)";
                            GrdInv[0, 16] = "UTGST(%)";
                            GrdInv[0, 17] = "CGST(9%) Amount";
                            GrdInv[0, 18] = "CGST (14%)Amount";
                            GrdInv[0, 19] = "SGST (9%)Amount";
                            GrdInv[0, 20] = "SGST (14%) Amount";
                            GrdInv[0, 21] = "IGST (18%)Amount";
                            GrdInv[0, 22] = "IGST (28%)Amount";
                            GrdInv[0, 23] = "UTGST Amount";
                            GrdInv[0, 24] = "Tax Total";
                            GrdInv[0, 25] = "TCS ON SALES";
                            GrdInv[0, 26] = "Gross Total";
                            GrdInv[0, 27] = "Total Qty";
                            // GrdInv[0, 28] = "Total Qty";



                            //GrdInv.OutlineCol = 0;
                            GrdInv.set_ColWidth(0, 200);
                            GrdInv.set_ColWidth(1, 200);
                            GrdInv.set_ColWidth(2, 150);
                            GrdInv.set_ColWidth(3, 200);
                            GrdInv.set_ColWidth(4, 150);
                            GrdInv.set_ColWidth(5, 150);
                            GrdInv.set_ColWidth(6, 150);
                            GrdInv.set_ColWidth(7, 150);
                            GrdInv.set_ColWidth(8, 150);
                            GrdInv.set_ColWidth(9, 150);
                            GrdInv.set_ColWidth(10, 150);
                            GrdInv.set_ColWidth(11, 150);
                            GrdInv.set_ColWidth(12, 150);
                            GrdInv.set_ColWidth(13, 150);
                            GrdInv.set_ColWidth(14, 150);
                            GrdInv.set_ColWidth(15, 150);
                            GrdInv.set_ColWidth(16, 150);
                            GrdInv.set_ColWidth(17, 150);
                            GrdInv.set_ColWidth(18, 150);
                            GrdInv.set_ColWidth(19, 150);
                            GrdInv.set_ColWidth(20, 150);
                            GrdInv.set_ColWidth(21, 150);
                            GrdInv.set_ColWidth(22, 150);
                            GrdInv.set_ColWidth(23, 150);
                            GrdInv.set_ColWidth(24, 150);
                            GrdInv.set_ColWidth(25, 150);
                            GrdInv.set_ColWidth(26, 150);
                            GrdInv.set_ColWidth(27, 150);
                            //   GrdInv.set_ColWidth(28, 150);


                            int j = 0;
                            for (int i = 0; i < dtL1.Rows.Count; i++)
                            {
                                GrdInv.Rows = GrdInv.Rows + 1;
                                GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["BillNo"].ToString();
                                GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["CustomerCode"].ToString(); ;
                                GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustomerName"].ToString();
                                GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Amount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["PackForwardAmt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["FreightAmt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["DiscountAmount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["SubTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["GstPer"].ToString();
                                GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["CGST9"].ToString();
                                GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["CGST14"].ToString();
                                GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["SGST9"].ToString();
                                GrdInv[GrdInv.Rows - 1, 13] = dtL1.Rows[i]["SGST14"].ToString();
                                GrdInv[GrdInv.Rows - 1, 14] = dtL1.Rows[i]["IGST18"].ToString();
                                GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["IGST28"].ToString();
                                GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["UTGST"].ToString(); ;
                                GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["CGST9Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 18] = dtL1.Rows[i]["CGST14Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 19] = dtL1.Rows[i]["SGST9Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 20] = dtL1.Rows[i]["SGST14Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 21] = dtL1.Rows[i]["IGST18Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 22] = dtL1.Rows[i]["IGST28Amt"].ToString();
                                GrdInv[GrdInv.Rows - 1, 23] = dtL1.Rows[i]["UTGSTAmount"].ToString();
                                GrdInv[GrdInv.Rows - 1, 24] = dtL1.Rows[i]["TaxTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 25] = dtL1.Rows[i]["TcsOnSales"].ToString();
                                GrdInv[GrdInv.Rows - 1, 26] = dtL1.Rows[i]["GrossTotal"].ToString();
                                GrdInv[GrdInv.Rows - 1, 27] = dtL1.Rows[i]["TotalQty"].ToString();
                                //  GrdInv[GrdInv.Rows - 1, 28] = dtL1.Rows[i]["TotalQty"].ToString();




                                //double a = 0.00;
                                //double b = 0.00;
                                //double c = 0.00;
                                //a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                                //GrdInv[GrdInv.Rows - 1, 21] = Math.Round(a, 2).ToString("F2");
                                //GrdInv[GrdInv.Rows - 1, 22] = a;
                                j++;
                            }
                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 3; c <= 27; c++)
                            {
                                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                            }
                        }

                    }
                }

                else
                {

                    DtTally.Rows.Clear();
                    GrdInv.Rows = 1;
                    GrdInv.Cols = 0;
                    GrdInv.Cols = 29;
                    GrdInv.FixedRows = 1;
                    GrdInv.FixedCols = 1;
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, "");
                    if (dtL1.Rows.Count > 0)
                    {
                        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdInv.AllowDragging = AllowDraggingEnum.Both;
                        GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                        //GrdInv.DataSource = DtTally;
                        SW.SWRowHeaderNoComp(GrdInv);
                        GrdInv.AutoSizeCols();
                        GrdInv[0, 0] = "Bill No";
                        GrdInv[0, 1] = "Bill Date";
                        GrdInv[0, 2] = "Customer Code";
                        GrdInv[0, 3] = "Customer Name";
                        GrdInv[0, 4] = "Amount";
                        GrdInv[0, 5] = "Packing & Forwarding Amount";
                        GrdInv[0, 6] = "Freight Charges";
                        GrdInv[0, 7] = "Discount Amount";
                        GrdInv[0, 8] = "Sub Total";
                        GrdInv[0, 9] = "Tax Per";
                        GrdInv[0, 10] = "CGST(9%)";
                        GrdInv[0, 11] = "CGST(14%)";
                        GrdInv[0, 12] = "SGST(9%)";
                        GrdInv[0, 13] = "SGST(14%)";
                        GrdInv[0, 14] = "IGST(18%)";
                        GrdInv[0, 15] = "IGST(28%)";
                        GrdInv[0, 16] = "UTGST(%)";
                        GrdInv[0, 17] = "CGST(9%) Amount";
                        GrdInv[0, 18] = "CGST (14%)Amount";
                        GrdInv[0, 19] = "SGST (9%)Amount";
                        GrdInv[0, 20] = "SGST (14%) Amount";
                        GrdInv[0, 21] = "IGST (18%)Amount";
                        GrdInv[0, 22] = "IGST (28%)Amount";
                        GrdInv[0, 23] = "UTGST Amount";
                        GrdInv[0, 24] = "Tax Total";
                        GrdInv[0, 25] = "TCS ON SALES";
                        GrdInv[0, 26] = "Gross Total";
                        GrdInv[0, 27] = "PartCode";
                        GrdInv[0, 28] = "Total Qty";



                        //GrdInv.OutlineCol = 0;
                        GrdInv.set_ColWidth(0, 200);
                        GrdInv.set_ColWidth(1, 200);
                        GrdInv.set_ColWidth(2, 150);
                        GrdInv.set_ColWidth(3, 200);
                        GrdInv.set_ColWidth(4, 150);
                        GrdInv.set_ColWidth(5, 150);
                        GrdInv.set_ColWidth(6, 150);
                        GrdInv.set_ColWidth(7, 150);
                        GrdInv.set_ColWidth(8, 150);
                        GrdInv.set_ColWidth(9, 150);
                        GrdInv.set_ColWidth(10, 150);
                        GrdInv.set_ColWidth(11, 150);
                        GrdInv.set_ColWidth(12, 150);
                        GrdInv.set_ColWidth(13, 150);
                        GrdInv.set_ColWidth(14, 150);
                        GrdInv.set_ColWidth(15, 150);
                        GrdInv.set_ColWidth(16, 150);
                        GrdInv.set_ColWidth(17, 150);
                        GrdInv.set_ColWidth(18, 150);
                        GrdInv.set_ColWidth(19, 150);
                        GrdInv.set_ColWidth(20, 150);
                        GrdInv.set_ColWidth(21, 150);
                        GrdInv.set_ColWidth(22, 150);
                        GrdInv.set_ColWidth(23, 150);
                        GrdInv.set_ColWidth(24, 150);
                        GrdInv.set_ColWidth(25, 150);
                        GrdInv.set_ColWidth(26, 150);
                        GrdInv.set_ColWidth(27, 150);
                        GrdInv.set_ColWidth(28, 150);


                        int j = 0;
                        for (int i = 0; i < dtL1.Rows.Count; i++)
                        {
                            GrdInv.Rows = GrdInv.Rows + 1;
                            GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["BillNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["CustomerCode"].ToString(); ;
                            GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustomerName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Amount"].ToString();
                            GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["PackForwardAmt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["FreightAmt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["DiscountAmount"].ToString();
                            GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["SubTotal"].ToString();
                            GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["GstPer"].ToString();
                            GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["CGST9"].ToString();
                            GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["CGST14"].ToString();
                            GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["SGST9"].ToString();
                            GrdInv[GrdInv.Rows - 1, 13] = dtL1.Rows[i]["SGST14"].ToString();
                            GrdInv[GrdInv.Rows - 1, 14] = dtL1.Rows[i]["IGST18"].ToString();
                            GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["IGST28"].ToString();
                            GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["UTGST"].ToString(); ;
                            GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["CGST9Amt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 18] = dtL1.Rows[i]["CGST14Amt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 19] = dtL1.Rows[i]["SGST9Amt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 20] = dtL1.Rows[i]["SGST14Amt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 21] = dtL1.Rows[i]["IGST18Amt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 22] = dtL1.Rows[i]["IGST28Amt"].ToString();
                            GrdInv[GrdInv.Rows - 1, 23] = dtL1.Rows[i]["UTGSTAmount"].ToString();
                            GrdInv[GrdInv.Rows - 1, 24] = dtL1.Rows[i]["TaxTotal"].ToString();
                            GrdInv[GrdInv.Rows - 1, 25] = dtL1.Rows[i]["TcsOnSales"].ToString();
                            GrdInv[GrdInv.Rows - 1, 26] = dtL1.Rows[i]["GrossTotal"].ToString();
                            GrdInv[GrdInv.Rows - 1, 27] = dtL1.Rows[i]["PartCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 28] = dtL1.Rows[i]["TotalQty"].ToString();




                            //double a = 0.00;
                            //double b = 0.00;
                            //double c = 0.00;
                            //a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                            //GrdInv[GrdInv.Rows - 1, 21] = Math.Round(a, 2).ToString("F2");
                            //GrdInv[GrdInv.Rows - 1, 22] = a;
                            j++;
                        }
                        GrdInv.Subtotal(AggregateEnum.Clear);
                        for (int c = 3; c <= 28; c++)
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

        public void TallyInvoiceReport2()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 0;
                GrdInv.Cols = 34;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport2", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text,"","","");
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

                    GrdInv[0, 4] = "Address1";
                    GrdInv[0, 5] = "Address2";
                    GrdInv[0, 6] = "Address3";


                    GrdInv[0, 7] = "PartyGSTIN";
                    GrdInv[0, 8] = "CusCode";
                    GrdInv[0, 9] = "Category";
 
                    GrdInv[0, 10] = "ITEMCODE";
                    GrdInv[0, 11] = "ITEMNAME";
                    GrdInv[0, 12] = "CustPartNo";
                    GrdInv[0, 13] = "QTY";
                    GrdInv[0, 14] = "BASICRATE";
                    GrdInv[0, 15] = "UOM";
                    GrdInv[0, 16] = "CUSTPONO";

                    GrdInv[0, 17] = "ItemValue";
                    GrdInv[0, 18] = "Packing";
                    GrdInv[0, 19] = "AmorAdd";
                    GrdInv[0, 20] = "Freight";
                    GrdInv[0, 21] = "SubTotal";
                    GrdInv[0, 22] = "CGSTPer";
                    GrdInv[0, 23] = "CGSTAmount";
                    GrdInv[0, 24] = "SGSTPer";
                    GrdInv[0, 25] = "SGSTAmount";
                    GrdInv[0, 26] = "IGSTPer";
                    GrdInv[0, 27] = "IGSTAmount";
                    //GrdInv[0, 18] = "AmorLessAmt";
                    GrdInv[0, 28] = "TCS";
                    GrdInv[0, 29] = "NetAmount";
                    GrdInv[0, 30] = "RoundOff";
                    GrdInv[0, 31] = "Round";
                    GrdInv[0, 32] = "HSNCODE";
                    GrdInv[0, 33] = "State";


                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 300);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 150);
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
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);

                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 100);
                    GrdInv.set_ColWidth(26, 100);
                    GrdInv.set_ColWidth(27, 100);
                    GrdInv.set_ColWidth(28, 100);
                    GrdInv.set_ColWidth(29, 100);
                    GrdInv.set_ColWidth(30, 100);
                    GrdInv.set_ColWidth(31, 150);
                    GrdInv.set_ColWidth(32, 150);
                    GrdInv.set_ColWidth(33, 100);
                    //GrdInv.set_ColWidth(33, 100);
              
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

                        GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Address"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["OfficeAddress2"].ToString(); ;
                        GrdInv[GrdInv.Rows - 1, 6] = "";

                        GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["PartyGSTIN"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["CusCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["Category"].ToString();

                        GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["ITEMCODE"];
                        GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["ITEMNAME"];
                        GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["CustPartNo"];
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["QTY"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["BASICRATE"]);
                        GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["UOM"];
                        GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["CUSTPONO"];
                        
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 24] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 25] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 26] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 27] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
                        GrdInv[GrdInv.Rows - 1, 28] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
                        GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
                        GrdInv[GrdInv.Rows - 1, 30] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);
                        GrdInv[GrdInv.Rows - 1, 32] = dtL1.Rows[i]["Hsncode"];
                        GrdInv[GrdInv.Rows - 1, 33] = dtL1.Rows[i]["State"];

                        double a = 0.00;
                        double b = 0.00;
                        double c = 0.00;
                        a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                        GrdInv[GrdInv.Rows - 1, 31] = Math.Round(a, 2).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 22] = a;
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 17; c <= 31; c++)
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
        public void TallyInvoiceReporttechnovate()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 0;
                GrdInv.Cols = 34;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport2", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, MdlAuto.CompanyName, "", "");
                if (dtL1.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;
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

                    GrdInv[0, 4] = "Address1";
                    GrdInv[0, 5] = "Address2";
                    GrdInv[0, 6] = "Address3";


                    GrdInv[0, 7] = "PartyGSTIN";
                    GrdInv[0, 8] = "CusCode";
                    GrdInv[0, 9] = "Category";

                    GrdInv[0, 10] = "ITEMCODE";
                    GrdInv[0, 11] = "ITEMNAME";
                    GrdInv[0, 12] = "CustPartNo";
                    GrdInv[0, 13] = "QTY";
                    GrdInv[0, 14] = "BASICRATE";
                    GrdInv[0, 15] = "UOM";
                    GrdInv[0, 16] = "CUSTPONO";

                    GrdInv[0, 17] = "ItemValue";
                    GrdInv[0, 18] = "Packing";
                    GrdInv[0, 19] = "AmorAdd";
                    GrdInv[0, 20] = "Freight";
                    GrdInv[0, 21] = "SubTotal";
                    GrdInv[0, 22] = "CGSTPer";
                    GrdInv[0, 23] = "CGSTAmount";
                    GrdInv[0, 24] = "SGSTPer";
                    GrdInv[0, 25] = "SGSTAmount";
                    GrdInv[0, 26] = "IGSTPer";
                    GrdInv[0, 27] = "IGSTAmount";
                    //GrdInv[0, 18] = "AmorLessAmt";
                    GrdInv[0, 28] = "TCS";
                    GrdInv[0, 29] = "NetAmount";
                    GrdInv[0, 30] = "RoundOff";
                    GrdInv[0, 31] = "Round";
                    GrdInv[0, 32] = "HSNCODE";
                    GrdInv[0, 33] = "State";


                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 300);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 150);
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
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);

                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 100);
                    GrdInv.set_ColWidth(26, 100);
                    GrdInv.set_ColWidth(27, 100);
                    GrdInv.set_ColWidth(28, 100);
                    GrdInv.set_ColWidth(29, 100);
                    GrdInv.set_ColWidth(30, 100);
                    GrdInv.set_ColWidth(31, 150);
                    GrdInv.set_ColWidth(32, 150);
                    GrdInv.set_ColWidth(33, 100);
                    //GrdInv.set_ColWidth(33, 100);

                    //GrdInv.set_ColWidth(22, 100);


                    int j = 0;
                    string PrevInvoiceNo = "";
                    string CurrentInvoiceNo = ""; 

                    for (int i = 0; i < dtL1.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["Type"].ToString();

                        CurrentInvoiceNo = dtL1.Rows[i]["BillNoSubStk"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtL1.Rows[i]["BillNoSubStk"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["BillDate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustName"].ToString();

                        GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["Address"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["OfficeAddress2"].ToString(); ;
                        GrdInv[GrdInv.Rows - 1, 6] = "";

                        GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["PartyGSTIN"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["CusCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["Category"].ToString();

                        GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["ITEMCODE"];
                        GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["ITEMNAME"];
                        GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["CustPartNo"];
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["QTY"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["BASICRATE"]);
                        GrdInv[GrdInv.Rows - 1, 15] = dtL1.Rows[i]["UOM"];
                        GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["CUSTPONO"];

                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 24] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 25] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 26] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 27] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);

                        if (PrevInvoiceNo != CurrentInvoiceNo)
                        {
                            PrevInvoiceNo = dtL1.Rows[i]["BillNoSubStk"].ToString();
                            GrdInv[GrdInv.Rows - 1, 28] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 28] = "0.00";
                        }




                       // GrdInv[GrdInv.Rows - 1, 28] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
                        GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
                        GrdInv[GrdInv.Rows - 1, 30] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);
                        GrdInv[GrdInv.Rows - 1, 32] = dtL1.Rows[i]["Hsncode"];
                        GrdInv[GrdInv.Rows - 1, 33] = dtL1.Rows[i]["State"];

                        double a = 0.00;
                        double b = 0.00;
                        double c = 0.00;
                        a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                        GrdInv[GrdInv.Rows - 1, 31] = Math.Round(a, 2).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 22] = a;
                        j++;
                    }
                    //GrdInv.set_MergeCol(28, true);
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 17; c <= 31; c++)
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
        public void TallyInvoiceReportRams()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 0;
                GrdInv.Cols = 39;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                if (CmbInvType.Text =="Supplementary")
                {
                    dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallySupReport", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, "", "", "");
                }
                else
                {
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport3", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, "", "", "");
                }
                    if (dtL1.Rows.Count > 0)
                {
                   // GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                    //GrdInv.DataSource = DtTally;
                    SW.SWRowHeaderNoComp(GrdInv);
                    GrdInv.AutoSizeCols();
                    GrdInv[0, 0] = "Invoice Type";
                    GrdInv[0, 1] = "Bill No SubStk";
                    GrdInv[0, 2] = "Bill Date";
                    GrdInv[0, 3] = "CustName";
                    GrdInv[0, 4] = "PartyGSTIN";
                    GrdInv[0, 5] = "CusCode";

                    GrdInv[0, 6] = "Customer Office Address 1";
                    GrdInv[0, 7] = "Customer Office Address 2";
                    GrdInv[0, 8] = "Customer Address Factory 1";
                    GrdInv[0, 9] = "Customer Address Factory 2";
                    GrdInv[0, 10] = "City";
                    GrdInv[0, 11] = "State";
                    GrdInv[0, 12] = "PDI No & Date";
                    GrdInv[0, 13] = "PO No & Date";
                    GrdInv[0, 14] = "Pincode";
                    GrdInv[0, 15] = "Type of Supply";
                    GrdInv[0, 16] = "Mode of Dispatch";

                
                    //GrdInv[0, 6] = "Category";

                    ////GrdInv[0, 10] = "ITEMCODE";
                    GrdInv[0, 17] = "ITEMNAME";
                    //GrdInv[0, 17] = "CustomerPartNo";
                   
                    //GrdInv[0, 12] = "CustPartNo";
                    GrdInv[0, 18] = "QTY";
                    GrdInv[0, 19] = "BASICRATE";
                    GrdInv[0, 20] = "UOM";
                    //GrdInv[0, 16] = "CUSTPONO";

                    GrdInv[0, 21] = "ItemValue";
                    GrdInv[0, 22] = "Packing";
                    GrdInv[0, 23] = "AmorAdd";
                    GrdInv[0, 24] = "Freight";
                    GrdInv[0, 25] = "SubTotal";
                    GrdInv[0, 26] = "CGSTPer";
                    GrdInv[0, 27] = "CGSTAmount";
                    GrdInv[0, 28] = "SGSTPer";
                    GrdInv[0, 29] = "SGSTAmount";
                    GrdInv[0, 30] = "IGSTPer";
                    GrdInv[0, 31] = "IGSTAmount";
                    //GrdInv[0, 18] = "AmorLessAmt";
                    GrdInv[0, 32] = "TCS";
                    GrdInv[0, 33] = "NetAmount";
                    GrdInv[0, 34] = "RoundOff";
                    GrdInv[0, 35] = "Round";
                    //GrdInv[0, 26] = "HSNCODE";
                   // GrdInv[0, 33] = "State";
                    GrdInv[0, 36] = "Ack No";
                    GrdInv[0, 37] = "Ack Date";
                    GrdInv[0, 38] = "IRN";

                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 300);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 150);
                    GrdInv.set_ColWidth(9, 150);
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
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);

                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 100);
                    GrdInv.set_ColWidth(26, 100);
                    GrdInv.set_ColWidth(27, 100);
                    GrdInv.set_ColWidth(28, 100);
                    GrdInv.set_ColWidth(29, 100);
                    GrdInv.set_ColWidth(30, 100);


                    GrdInv.set_ColWidth(31, 100);
                    GrdInv.set_ColWidth(32, 100);
                    GrdInv.set_ColWidth(33, 100);
                    GrdInv.set_ColWidth(34, 100);
                    GrdInv.set_ColWidth(35, 100);
                    GrdInv.set_ColWidth(36, 100);
                    GrdInv.set_ColWidth(37, 100);
                    GrdInv.set_ColWidth(38, 100);
                    //GrdInv.set_ColWidth(36, 100);
                    //GrdInv.set_ColWidth(37, 100);
                    //GrdInv.set_ColWidth(31, 150);
                    //GrdInv.set_ColWidth(32, 150);
                    //GrdInv.set_ColWidth(33, 100);
                    //GrdInv.set_ColWidth(33, 100);

                    //GrdInv.set_ColWidth(22, 100);


                    int j = 0;
                    for (int i = 0; i < dtL1.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtL1.Rows[i]["BillNoSubStk"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["BillDate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtL1.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustName"].ToString();

                        GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["PartyGSTIN"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["CusCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["OfficeAddress1"].ToString();

                        GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["OfficeAddress2"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["FactoryAddress1"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtL1.Rows[i]["FactoryAddress2"].ToString();


                        GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["City"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["state"].ToString();

                        if (Convert.ToString(dtL1.Rows[i]["PreDespatchNo"]) == "")
                        {
                            GrdInv[GrdInv.Rows - 1, 12] = "";
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["PreDespatchNo"].ToString() + "&" + Convert.ToDateTime(dtL1.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToString(dtL1.Rows[i]["CUSTPONO"]) == "")
                        {
                            GrdInv[GrdInv.Rows - 1, 13] = "";
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 13] = dtL1.Rows[i]["CUSTPONO"].ToString() + "&" + Convert.ToDateTime(dtL1.Rows[i]["CustomerPoDate"]).ToString("dd/MM/yyyy");
                        }
                        
                        
                       


                        GrdInv[GrdInv.Rows - 1, 14] = dtL1.Rows[i]["PinCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = "Domestic";
                        GrdInv[GrdInv.Rows - 1, 16] = dtL1.Rows[i]["ModeOfTransport"].ToString();

                        //GrdInv[GrdInv.Rows - 1, 10] = dtL1.Rows[i]["ITEMCODE"];
                        //GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["ITEMNAME"];
                        GrdInv[GrdInv.Rows - 1, 17] = dtL1.Rows[i]["CustomerPartNo"];
                        //GrdInv[GrdInv.Rows - 1, 12] = dtL1.Rows[i]["CustPartNo"];
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["QTY"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["BASICRATE"]);
                        GrdInv[GrdInv.Rows - 1, 20] = dtL1.Rows[i]["UOM"];
                        //GrdInv[GrdInv.Rows - 1, 11] = dtL1.Rows[i]["CUSTPONO"];

                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
                        GrdInv[GrdInv.Rows - 1, 24] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 25] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
                        GrdInv[GrdInv.Rows - 1, 26] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 27] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 28] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 30] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 31] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
                        GrdInv[GrdInv.Rows - 1, 32] = Convert.ToString(dtL1.Rows[i]["TCS"]);
                        GrdInv[GrdInv.Rows - 1, 33] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
                        GrdInv[GrdInv.Rows - 1, 34] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);
                      //  GrdInv[GrdInv.Rows - 1, 32] = dtL1.Rows[i]["Hsncode"];
                        //GrdInv[GrdInv.Rows - 1, 33] = dtL1.Rows[i]["State"];
                        GrdInv[GrdInv.Rows - 1, 36] = dtL1.Rows[i]["AckNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 37] = dtL1.Rows[i]["AckDt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 38] = dtL1.Rows[i]["IRN"].ToString();

                        double a = 0.00;
                        double b = 0.00;
                        double c = 0.00;
                        a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                        GrdInv[GrdInv.Rows - 1, 35] = Math.Round(a, 2).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 22] = a;
                        j++;
                    }

                   // GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 21; c <= 35; c++)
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
                if (CmbTally.Checked == false)
                {
                    //if (TxtLocationCode.Text != "")
                    //{
                    if (MdlAuto.CompanyName == "Sri Sivasakthi Auto Ancillaries Madras P Ltd")
                    {
                        if (CmbInvType.Text != "Export Invoice")
                        {
                            LoadReport2();
                        }
                        else
                        {
                            ExportInvoice();
                        }
                       
                    }
                   
                    else if(ChkCancel.Checked == false)
                    {
                        if (MdlAuto.CompanyName == "CKB")
                        {
                            if (CmbInvType.Text == "Export Invoice")
                            {
                                ExportInvoice();
                            }
                            else
                            {
                                LoadReportCkb();
                            }
                        }
                        else
                        {
                            if (CmbInvType.Text == "Export Invoice")
                            {
                                ExportInvoice();
                            }
                            else
                            {
                                LoadReport1();
                            }
                        }
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Location Code should not be empty");
                    //}
                }
                else if (MdlAuto.CompanyName == "Sri Ganeshraam Enterprises" || MdlAuto.CompanyName.ToUpper().Contains("POLYFIT FABRICATORS PVT LTD"))
                {
                    TallyInvoiceReport2();
                }
                else if (MdlAuto.CompanyName.ToUpper().Contains("TEKNOVATE"))
                {
                    TallyInvoiceReporttechnovate();
                }
                else if (MdlAuto.CompanyName == "PADMA MINES & MINERALS CORPORATION" )
                {
                    TallyInvoiceReport3();
                }
                else if (MdlAuto.CompanyName == "GOKUL AUTOTECH PVT LTD" )
                {
                    GokulAutotech();
                }
                else if (MdlAuto.CompanyName == "RAMS ENGINEERING INDUSTRIES")
                {
                    TallyInvoiceReportRams();
                }
                else if (ChkCancel.Checked == false)
                {
                    //TallyLoadReport();
                    if (MdlAuto.CompanyName == "Sri Sivasakthi Auto Ancillaries Madras P Ltd")
                    {
                        TallyLoadReport2();
                    }
                    else
                    {
                        TallyInvoiceReport1();
                    }
                }

                if (ChkCancel.Checked == true)
                {
                    if (CmbInvType.Text == "Export Invoice")
                    {
                        ExportInvoiceCancel();
                    }
                    else
                    {
                        LoadReport3();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //DataTable DtTally = new DataTable();
        public void TallyInvoiceReport3()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 0;
                GrdInv.Cols = 25;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text,"","");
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

                    GrdInv[0, 7] = "ITEMCODE";
                    GrdInv[0, 8] = "ITEMNAME";
                    GrdInv[0, 9] = "CustPartNo";

                    GrdInv[0, 10] = "ItemValue";
                    GrdInv[0, 11] = "Packing";
                    GrdInv[0, 12] = "AmorAdd";
                    GrdInv[0, 13] = "Freight";
                    GrdInv[0, 14] = "SubTotal";
                    GrdInv[0, 15] = "CGSTPer";
                    GrdInv[0, 16] = "CGSTAmount";
                    GrdInv[0, 17] = "SGSTPer";
                    GrdInv[0, 18] = "SGSTAmount";
                    GrdInv[0, 19] = "IGSTPer";
                    GrdInv[0, 20] = "IGSTAmount";
                    //GrdInv[0, 18] = "AmorLessAmt";
                    GrdInv[0, 21] = "TCS";
                    GrdInv[0, 22] = "NetAmount";
                    GrdInv[0, 23] = "RoundOff";
                    GrdInv[0, 24] = "Round";


                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 150);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 100);
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 200);
                    GrdInv.set_ColWidth(9, 150);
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
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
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

                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToString(dtL1.Rows[i]["ITEMCODE"]);
                        GrdInv[GrdInv.Rows - 1, 8] = Convert.ToString(dtL1.Rows[i]["ITEMNAME"]);
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToString(dtL1.Rows[i]["CustPartNo"]);

                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);

                        double a = 0.00;
                        double b = 0.00;
                        double c = 0.00;
                        a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                        GrdInv[GrdInv.Rows - 1, 24] = Math.Round(a, 2).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 22] = a;
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 10; c <= 24; c++)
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
        public void ExportInvoice()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 28;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, MdlAuto.StrAccYear, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Export Invoice", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text,"","","");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Export Invoice No";
                    GrdInv[0, 1] = "Export Invoice Dt";
                    GrdInv[0, 2] = "Voucher Type";
                    GrdInv[0, 3] = "Customer Code";
                    GrdInv[0, 4] = "Customer Name";
                    GrdInv[0, 5] = "Part No";
                    GrdInv[0, 6] = "Part Name";
                    GrdInv[0, 7] = "Customer Part No";
                    GrdInv[0, 8] = "Wo no";
                    GrdInv[0, 9] = "Wo date";
                    GrdInv[0, 10] = "IEC No";
                    GrdInv[0, 11] = "Qty";
                    GrdInv[0, 12] = "Basic Rate";
                    GrdInv[0, 13] = "Amount";
                    GrdInv[0, 14] = "Packing Rate";
                    GrdInv[0, 15] = "Packing Amount";
                    GrdInv[0, 16] = "Frieght Rate";
                    GrdInv[0, 17] = "Frieght Amount";
                    GrdInv[0, 18] = "Tax Per";
                    GrdInv[0, 19] = "CGST Per";
                    GrdInv[0, 20] = "CGST Amount";
                    GrdInv[0, 21] = "SGST Per";
                    GrdInv[0, 22] = "SGST Amount";
                    GrdInv[0, 23] = "IGST Per";
                    GrdInv[0, 24] = "IGST Amount";
                    GrdInv[0, 25] = "Insurance Rate";
                    GrdInv[0, 26] = "Insurance Amount";
                    GrdInv[0, 27] = "Total Amount";
                 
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
                    GrdInv.set_ColWidth(22, 150);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 150);
                    GrdInv.set_ColWidth(26, 150);
                    GrdInv.set_ColWidth(27, 150);
                  


                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["ExportInvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartName"].ToString();
                        
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["Wono"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["Wodt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["IECno"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Qty"];
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Rate"];
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["TotalINR"];
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["PackRate"];
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["PackAmount"];
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["FrieghtRate"];
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["FrieghtAmount"];
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["TaxPer"];

                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["CGSTPer"];
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["CGSTAmount"];

                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["SGSTPer"];
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["SGSTAmount"];

                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["IGSTPer"];

                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["IGSTAmount"];
                        GrdInv[GrdInv.Rows - 1, 25] = Math.Round(Convert.ToDouble(dtM.Rows[i]["InsuranceRate"]),2);

                        GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["InsuranceAmount"];
                        GrdInv[GrdInv.Rows - 1, 27] = Math.Round(Convert.ToDouble(dtM.Rows[i]["TotalAmount"]), 2);

                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 11; c < 28; c++)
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                GrdInv.Cols = 33;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text,"");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    //GrdInv[0, 0] = "Voucher No";
                    //GrdInv[0, 1] = "Voucher Date";
                    //GrdInv[0, 2] = "Voucher Type";
                    //GrdInv[0, 3] = "Party Name";
                    //GrdInv[0, 4] = "Category";
                    //GrdInv[0, 5] = "Item Code";
                    //GrdInv[0, 6] = "PO No";
                    //GrdInv[0, 7] = "Po Date";
                    //GrdInv[0, 8] = "Customer OrderNo";
                    //GrdInv[0, 9] = "Customer PartNo";
                    //GrdInv[0, 10] = "Item Name";
                    //GrdInv[0, 11] = "Qty";
                    //GrdInv[0, 12] = "Basic Rate";
                    //GrdInv[0, 13] = "Amortisation Rate";
                    //GrdInv[0, 14] = "Sales Amount";
                    //GrdInv[0, 15] = "Amortisation Amount";
                    //GrdInv[0, 16] = "Packing Rate";
                    //GrdInv[0, 17] = "Packing";
                    //// GrdInv[0, 18] = "Cenvat";
                    //GrdInv[0, 18] = "Tax";
                    //GrdInv[0, 19] = "CGSTPer";
                    //GrdInv[0, 20] = "CGSTAmount";
                    //GrdInv[0, 21] = "SGSTPer";
                    //GrdInv[0, 22] = "SGSTAmount";
                    //GrdInv[0, 23] = "IGSTPer";
                    //GrdInv[0, 24] = "IGSTAmount";
                    //GrdInv[0, 25] = "UTGSTPer";
                    //GrdInv[0, 26] = "UTGSTAmount";
                    ////GrdInv[0, 12] = "SH Cess";
                    //GrdInv[0, 27] = "Freight Rate";
                    ////////GrdInv[0, 14] = "VAT 14.5%";
                    ////////GrdInv[0, 15] = "CST 1%";
                    ////////GrdInv[0, 16] = "CST 2%";
                    //GrdInv[0, 28] = "Freight Amount";
                    //GrdInv[0, 29] = "TCS Amount";
                    //GrdInv[0, 30] = "AMTTax";
                    //GrdInv[0, 31] = "AMTCGSTPer";
                    //GrdInv[0, 32] = "AMTCGSTAmount";
                    //GrdInv[0, 33] = "AMTSGSTPer";
                    //GrdInv[0, 34] = "AMTSGSTAmount";
                    //GrdInv[0, 35] = "AMTIGSTPer";
                    //GrdInv[0, 36] = "AMTIGSTAmount";
                    //GrdInv[0, 37] = "AMTUTGSTPer";
                    //GrdInv[0, 38] = "AMTUTGSTAmount";
                    //GrdInv[0, 39] = "TotalAmount";


                    //GrdInv[0, 40] = "Remarks";


                    GrdInv[0, 0] = "Voucher Type";
                    GrdInv[0, 1] = "Voucher No";
                    GrdInv[0, 2] = "Voucher Date";
                    GrdInv[0, 3] = "Customer Code";
                    GrdInv[0, 4] = "Customer Name";
                    GrdInv[0, 5] = "Category";
                    GrdInv[0, 6] = "Item Code";
                    GrdInv[0, 7] = "PO No";
                    GrdInv[0, 8] = "Po Date";
                    GrdInv[0, 9] = "Customer OrderNo";
                    GrdInv[0, 10] = "Customer PartNo";
                    GrdInv[0, 11] = "Item Name";
                    GrdInv[0, 12] = "Qty";
                    GrdInv[0, 13] = "Rate";
                    GrdInv[0, 14] = "Amount";
                    GrdInv[0, 15] = "Packing";
                    GrdInv[0, 16] = "Amortisation Amount";
                    GrdInv[0, 17] = "Freight Amount";
                    GrdInv[0, 18] = "GSTPer";
                    GrdInv[0, 19] = "CGSTPer";
                    GrdInv[0, 20] = "CGSTAmount";
                    GrdInv[0, 21] = "SGSTPer";
                    GrdInv[0, 22] = "SGSTAmount";
                    GrdInv[0, 23] = "IGSTPer";
                    GrdInv[0, 24] = "IGSTAmount";
                    // GrdInv[0, 18] = "Cenvat";
                    GrdInv[0, 25] = "UTGSTPer";
                    GrdInv[0, 26] = "UTGSTAmount";
                    GrdInv[0, 27] = "TCS Amount";
                    GrdInv[0, 28] = "Net Amount";
                    GrdInv[0, 29] = "HSN NO";
                    GrdInv[0, 30] = "State";
                    GrdInv[0, 31] = "GSTInNo";
                    GrdInv[0, 32] = "Remarks";
                    //GrdInv[0, 24] = "";
                    //GrdInv[0, 25] = "";
                    //GrdInv[0, 26] = "";
                    ////GrdInv[0, 12] = "SH Cess";
                    //GrdInv[0, 27] = "Freight Rate";
                    ////////GrdInv[0, 14] = "VAT 14.5%";
                    ////////GrdInv[0, 15] = "CST 1%";
                    ////////GrdInv[0, 16] = "CST 2%";
                    //GrdInv[0, 28] = "";
                    //GrdInv[0, 29] = "TCS Amount";
                    //GrdInv[0, 30] = "AMTTax";
                    //GrdInv[0, 31] = "AMTCGSTPer";
                    //GrdInv[0, 32] = "AMTCGSTAmount";
                    //GrdInv[0, 33] = "AMTSGSTPer";
                    //GrdInv[0, 34] = "AMTSGSTAmount";
                    //GrdInv[0, 35] = "AMTIGSTPer";
                    //GrdInv[0, 36] = "AMTIGSTAmount";
                    //GrdInv[0, 37] = "AMTUTGSTPer";
                    //GrdInv[0, 38] = "AMTUTGSTAmount";
                    //GrdInv[0, 39] = "TotalAmount";


                    //GrdInv[0, 40] = "Remarks";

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
                    GrdInv.set_ColWidth(32, 200);




                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd-MM-yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();

                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["Category"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["PONo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["PODate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["CustomerPONo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["PartName"].ToString();

                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Qty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["Rate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["Amount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["PackAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["AmorAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["ForwardingAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["GstPer"];
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["EDPer"];
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["EDAmt"];
                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["TaxPer"];
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["TaxAmt"];
                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["SerTaxPer"];
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["SerTaxAmt"];
                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["SBcessPer"];

                        GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["SBcessAmount"];
                        GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["TCS"];
                        GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["TotalAmount"];

                        GrdInv[GrdInv.Rows - 1, 29] = dtM.Rows[i]["TariffNo"];
                        GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["State"];


                        GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["GstInNo"];
                        GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["Remarks"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i][""];

                        //GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i][""];
                        //GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i][""];
                        //GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["Forwardingper"];
                        //GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["ForwardingAmt"];

                        //GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtM.Rows[i]["TCS"]).ToString("N2");

                        ////GrdInv[0, 27] = dtM.Rows[i]["SerTaxAmt"];
                        //////GrdInv[0, 14] = "VAT 14.5%";
                        //////GrdInv[0, 15] = "CST 1%";
                        //////GrdInv[0, 16] = "CST 2%";
                        ////GrdInv[0, 28] = dtM.Rows[i]["SerTaxAmt"];


                        //GrdInv[GrdInv.Rows - 1, 39] = dtM.Rows[i][""];

                        //GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["AmtGST"];

                        //GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["AmtCGSPer"];
                        //GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["AmtCGSTAmount"];

                        //GrdInv[GrdInv.Rows - 1, 33] = dtM.Rows[i]["AmtSGSTPer"];
                        //GrdInv[GrdInv.Rows - 1, 34] = dtM.Rows[i]["AmtSGSTAmount"];


                        //GrdInv[GrdInv.Rows - 1, 35] = dtM.Rows[i]["AmtIGSTper"];
                        //GrdInv[GrdInv.Rows - 1, 36] = dtM.Rows[i]["AmtIGSTAmount"];

                        //GrdInv[GrdInv.Rows - 1, 37] = dtM.Rows[i]["AmtUGSTPer"];
                        //GrdInv[GrdInv.Rows - 1, 38] = dtM.Rows[i]["AmtUSGTAmount"];

                        //GrdInv[GrdInv.Rows - 1, 40] = dtM.Rows[i]["Remarks"].ToString();
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 12; c < 29; c++)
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
        public void TallyLoadReport2()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                //GrdInv.Cols = 0;
                GrdInv.Cols = 26;
                ////GrdInv.FixedRows = 1;
                ////GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "TallyInvoiceReport1", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text,"");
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
                    GrdInv[0, 5] = "State";
                    GrdInv[0, 6] = "CusCode";
                    GrdInv[0, 7] = "Category";
                    GrdInv[0, 8] = "Qty";
                    GrdInv[0, 9] = "ItemValue";
                    GrdInv[0, 10] = "Packing";
                    GrdInv[0, 11] = "AmorAdd";
                    GrdInv[0, 12] = "Freight";
                    GrdInv[0, 13] = "SubTotal";
                    GrdInv[0, 14] = "CGSTPer";
                    GrdInv[0, 15] = "CGSTAmount";
                    GrdInv[0, 16] = "SGSTPer";
                    GrdInv[0, 17] = "SGSTAmount";
                    GrdInv[0, 18] = "IGSTPer";
                    GrdInv[0, 19] = "IGSTAmount";
                    GrdInv[0, 20] = "AmorLessAmt";
                    GrdInv[0, 21] = "TCS";
                    GrdInv[0, 22] = "NetAmount";
                    GrdInv[0, 23] = "RoundOff";
                    GrdInv[0, 24] = "Round";
                    GrdInv[0, 25] = "HSNCODE";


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
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 100);


                    int j = 0;
                    for (int i = 0; i < dtL1.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtL1.Rows[i]["BillNoSubStk"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dtL1.Rows[i]["BillDate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["CustName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["PartyGSTIN"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = SW.SWGet_Name("State","Tbl_CustomerHt","CustomerCode", dtL1.Rows[i]["CusCode"].ToString());
                        GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["CusCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtL1.Rows[i]["Category"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtL1.Rows[i]["Qty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDouble(dtL1.Rows[i]["ItemValue"]);
                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDouble(dtL1.Rows[i]["Packing"]);
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDouble(dtL1.Rows[i]["AmorAdd"]);
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["SubTotal"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["CGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtL1.Rows[i]["SGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["IGSTPer"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["TCS"]);
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["NetAmount"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);
                        GrdInv[GrdInv.Rows - 1, 25] = dtL1.Rows[i]["HSNNo"];

                        double a = 0.00;
                        double b = 0.00;
                        double c = 0.00;
                        a = Convert.ToDouble(dtL1.Rows[i]["RoundOff"].ToString()) - Convert.ToDouble(dtL1.Rows[i]["NetAmount"].ToString());
                        GrdInv[GrdInv.Rows - 1, 24] = Math.Round(a, 2).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 22] = a;
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 6; c <= 24; c++)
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
        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        //public void ExportFlexGridToExcel()
        //{
        //    SaveFileDialog sfd = new SaveFileDialog();
        //    sfd.Filter = "Excel (*.xls)|*.xls";     // Excel 2003
        //    sfd.FileName = "InvoiceExport.xls";

        //    if (sfd.ShowDialog() != DialogResult.OK)
        //        return;

        //    string fileName = sfd.FileName;

        //    // 1️⃣ Export FlexGrid
        //    GrdInv.SaveExcel(
        //        fileName,
        //        FileFlags.IncludeFixedCells
        //    );

        //    // 2️⃣ Open Excel (FULLY QUALIFIED – NO USING)
        //    Microsoft.Office.Interop.Excel.Application excelApp =
        //        new Microsoft.Office.Interop.Excel.Application();

        //    excelApp.DisplayAlerts = false;

        //    Microsoft.Office.Interop.Excel.Workbook workbook =
        //        excelApp.Workbooks.Open(fileName);

        //    Microsoft.Office.Interop.Excel.Worksheet worksheet =
        //        (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets[1];

        //    Microsoft.Office.Interop.Excel.Range usedRange =
        //        worksheet.UsedRange;

        //    // 3️⃣ 🔥 FIX: Convert TEXT → NUMBER
        //    usedRange.Value2 = usedRange.Value2;

        //    // 4️⃣ OPTIONAL – Set numeric column format
        //    // Example: Qty, Rate, Amount
        //    // worksheet.Range["C:F"].NumberFormat = "#,##0.00";

        //    // 5️⃣ Apply FULL borders
        //    usedRange.Borders.LineStyle =
        //        Microsoft.Office.Interop.Excel.XlLineStyle.xlContinuous;

        //    usedRange.Borders.Weight =
        //        Microsoft.Office.Interop.Excel.XlBorderWeight.xlThin;

        //    usedRange.Borders.Color =
        //        ColorTranslator.ToOle(Color.Black);

        //    // 6️⃣ AutoFit columns
        //    usedRange.Columns.AutoFit();

        //    // 7️⃣ Save & Close
        //    workbook.Save();
        //    workbook.Close(false);
        //    excelApp.Quit();

        //    // 8️⃣ Release COM objects (VERY IMPORTANT)
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(usedRange);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

        //    // 9️⃣ Open exported file
        //    Process.Start(fileName);
        //}
        //public void ExportFlexGridToExcel()
        //{
        //    SaveFileDialog sfd = new SaveFileDialog();
        //    sfd.Filter = "Excel (*.xls)|*.xls";   // Excel 2003
        //    sfd.FileName = "InvoiceExport.xls";

        //    if (sfd.ShowDialog() != DialogResult.OK)
        //        return;

        //    string fileName = sfd.FileName;

        //    // 1️⃣ Export FlexGrid
        //    GrdInv.SaveExcel(
        //        fileName,
        //        FileFlags.IncludeFixedCells
        //    );

        //    // 2️⃣ Open Excel (FULLY QUALIFIED)
        //    Microsoft.Office.Interop.Excel.Application excelApp =
        //        new Microsoft.Office.Interop.Excel.Application();

        //    excelApp.DisplayAlerts = false;

        //    Microsoft.Office.Interop.Excel.Workbook workbook =
        //        excelApp.Workbooks.Open(fileName);

        //    Microsoft.Office.Interop.Excel.Worksheet worksheet =
        //        (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets[1];

        //    Microsoft.Office.Interop.Excel.Range usedRange =
        //        worksheet.UsedRange;

        //    // 3️⃣ Convert TEXT → NUMBER (IMPORTANT)
        //    usedRange.Value2 = usedRange.Value2;

        //    // 4️⃣ 🔥 FIX DATE FORMAT (dd/MM/yyyy)
        //    // Change column letter if your date column is different
        //    Microsoft.Office.Interop.Excel.Range dateColumn =
        //        worksheet.Range["B:B"];

        //    dateColumn.NumberFormat = "dd/MM/yyyy";

        //    // 5️⃣ OPTIONAL – Numeric column format
        //    // Example: Qty, Rate, Amount
        //    // worksheet.Range["C:F"].NumberFormat = "#,##0.00";

        //    // 6️⃣ Apply FULL borders
        //    usedRange.Borders.LineStyle =
        //        Microsoft.Office.Interop.Excel.XlLineStyle.xlContinuous;

        //    usedRange.Borders.Weight =
        //        Microsoft.Office.Interop.Excel.XlBorderWeight.xlThin;

        //    usedRange.Borders.Color =
        //        ColorTranslator.ToOle(Color.Black);

        //    // 7️⃣ AutoFit columns
        //    usedRange.Columns.AutoFit();

        //    // 8️⃣ Save & Close
        //    workbook.Save();
        //    workbook.Close(false);
        //    excelApp.Quit();

        //    // 9️⃣ Release COM objects (VERY IMPORTANT)
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(dateColumn);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(usedRange);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

        //    // 🔟 Open exported file
        //    Process.Start(fileName);
        //}
     
        //public void ExportFlexGridToExcel()
        //{
        //    SaveFileDialog sfd = new SaveFileDialog();
        //    sfd.Filter = "Excel (*.xls)|*.xls";
        //    sfd.FileName = "InvoiceExport.xls";
        //    if (sfd.ShowDialog() != DialogResult.OK)
        //        return;

        //    string fileName = sfd.FileName;

        //    // 1️⃣ Export FlexGrid
        //    GrdInv.SaveExcel(fileName, FileFlags.IncludeFixedCells);

        //    // 2️⃣ Open Excel
        //    var excelApp = new Microsoft.Office.Interop.Excel.Application();
        //    excelApp.DisplayAlerts = false;
        //    var workbook = excelApp.Workbooks.Open(fileName);
        //    var worksheet = (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets[1];
        //    var usedRange = worksheet.UsedRange;
        //    int lastRow = usedRange.Rows.Count;

        //    // 3️⃣ Fix Column B (InvoiceDate)
        //    for (int row = 2; row <= lastRow; row++)
        //    {
        //        var cell = worksheet.Cells[row, 2]
        //            as Microsoft.Office.Interop.Excel.Range;

        //        if (cell == null || cell.Value2 == null) continue;

        //        // ✅ Get raw value - try both Text and Value2
        //        string cellText = "";

        //        if (cell.Value2 is double)
        //        {
        //            // Already a numeric date - just apply format
        //            cell.NumberFormat = "dd/MM/yyyy";
        //            cell.HorizontalAlignment =
        //                Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
        //            continue;
        //        }
        //        else
        //        {
        //            cellText = cell.Value2.ToString().Trim();
        //        }

        //        if (string.IsNullOrEmpty(cellText)) continue;

        //        // ✅ Try parsing with multiple formats
        //        DateTime parsedDate;
        //        string[] dateFormats = new string[]
        //{
        //    "dd/MM/yyyy", "MM/dd/yyyy",
        //    "d/M/yyyy",   "M/d/yyyy",
        //    "dd-MM-yyyy", "MM-dd-yyyy",
        //    "yyyy-MM-dd", "dd/MM/yy",
        //    "MM/dd/yy",   "dd-MMM-yyyy",
        //    "M/d/yy",     "d/M/yy"
        //};

        //        bool parsed = DateTime.TryParseExact(
        //            cellText, dateFormats,
        //            System.Globalization.CultureInfo.InvariantCulture,
        //            System.Globalization.DateTimeStyles.None,
        //            out parsedDate);

        //        // ✅ If exact parse fails, try general parse
        //        if (!parsed)
        //        {
        //            parsed = DateTime.TryParse(cellText,
        //                System.Globalization.CultureInfo.InvariantCulture,
        //                System.Globalization.DateTimeStyles.None,
        //                out parsedDate);
        //        }

        //        if (parsed)
        //        {
        //            cell.Value2 = parsedDate.ToOADate();
        //            cell.NumberFormat = "dd/MM/yyyy";
        //            cell.HorizontalAlignment =
        //                Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
        //        }
        //    }

        //    // 4️⃣ Borders
        //    usedRange.Borders.LineStyle =
        //        Microsoft.Office.Interop.Excel.XlLineStyle.xlContinuous;
        //    usedRange.Borders.Weight =
        //        Microsoft.Office.Interop.Excel.XlBorderWeight.xlThin;

        //    // 5️⃣ AutoFit
        //    usedRange.Columns.AutoFit();

        //    // 6️⃣ Save & Close
        //    workbook.Save();
        //    workbook.Close(false);
        //    excelApp.Quit();

        //    // 7️⃣ Release COM
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(usedRange);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
        //    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

        //    // 8️⃣ Open file
        //    Process.Start(fileName);
        //}
        public void ExportFlexGridToExcel()
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";   // Excel 2003
            sfd.FileName = "InvoiceExport.xls";

            if (sfd.ShowDialog() != DialogResult.OK)
                return;

            string fileName = sfd.FileName;

            // 1️⃣ Export FlexGrid
            GrdInv.SaveExcel(
                fileName,
                FileFlags.IncludeFixedCells
            );

            // 2️⃣ Open Excel (FULLY QUALIFIED)
            Microsoft.Office.Interop.Excel.Application excelApp =
                new Microsoft.Office.Interop.Excel.Application();

            excelApp.DisplayAlerts = false;

            Microsoft.Office.Interop.Excel.Workbook workbook =
                excelApp.Workbooks.Open(fileName);

            Microsoft.Office.Interop.Excel.Worksheet worksheet =
                (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets[1];

            Microsoft.Office.Interop.Excel.Range usedRange =
                worksheet.UsedRange;

            // 3️⃣ Convert TEXT → NUMBER (IMPORTANT)
            //usedRange.Value2 = usedRange.Value2;

            // 4️⃣ 🔥 FIX DATE FORMAT (dd/MM/yyyy)
            // Change column letter if your date column is different
            Microsoft.Office.Interop.Excel.Range dateColumn =
                worksheet.Range["B:B"];

            dateColumn.NumberFormat = "dd/MM/yyyy";

            // 5️⃣ OPTIONAL – Numeric column format
            // Example: Qty, Rate, Amount
            // worksheet.Range["C:F"].NumberFormat = "#,##0.00";

            // 6️⃣ Apply FULL borders
            usedRange.Borders.LineStyle =
                Microsoft.Office.Interop.Excel.XlLineStyle.xlContinuous;

            usedRange.Borders.Weight =
                Microsoft.Office.Interop.Excel.XlBorderWeight.xlThin;

            usedRange.Borders.Color =
                ColorTranslator.ToOle(Color.Black);

            // 7️⃣ AutoFit columns
            usedRange.Columns.AutoFit();

            // 8️⃣ Save & Close
            workbook.Save();
            workbook.Close(false);
            excelApp.Quit();

            // 9️⃣ Release COM objects (VERY IMPORTANT)
            System.Runtime.InteropServices.Marshal.ReleaseComObject(dateColumn);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(usedRange);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

            // 🔟 Open exported file
            Process.Start(fileName);
        }
        private void BtnExport_Click(object sender, EventArgs e)
        {
            //if (CmbPrint.Text == "Export To Excel")
            //{
            //    GrdInv.FixedRows = 0;
            //    SaveFileDialog sfd = new SaveFileDialog();
            //    sfd.Filter = "Excel (*.xls)|*.xls";
            //    if (sfd.ShowDialog() == DialogResult.OK)
            //    {
            //        GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
            //        System.Diagnostics.Process.Start(sfd.FileName);
            //    }
            //}

            //if (CmbPrint.Text == "Export To CSV")
            //{

            //    DataTable Exp = new DataTable();
            //    DataTable Exp1 = new DataTable();
            //    Exp1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "ExportCSV", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, "", "");
            //    string filename = OpenSavefileDialog();
            //    //if (filename != "" || filename != null)
            //    if (filename != null)
            //    {
            //        CSVUtlity.ToCSV(Exp1, filename);
            //    }

            //}
            if (CmbPrint.Text == "Export To Excel")
            {
                //SaveFileDialog sfd = new SaveFileDialog();
                //sfd.Filter = "Excel (*.xls)|*.xls"; // keep .xls for VS2010 compatibility
                //sfd.FileName = "InvoiceExport.xls";

                //if (sfd.ShowDialog() == DialogResult.OK)
                //{
                //    string fileName = sfd.FileName;

                //    // 1️⃣ Export FlexGrid to Excel
                //    GrdInv.SaveExcel(fileName, C1.Win.C1FlexGrid.FileFlags.IncludeFixedCells);

                //    // 2️⃣ Apply FULL borders using Excel Interop
                //    var excelApp = new Microsoft.Office.Interop.Excel.Application();
                //    excelApp.DisplayAlerts = false;

                //    var workbook = excelApp.Workbooks.Open(fileName);
                //    var worksheet = (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets[1];

                //    var usedRange = worksheet.UsedRange;

                //    usedRange.Borders.LineStyle = Microsoft.Office.Interop.Excel.XlLineStyle.xlContinuous;
                //    usedRange.Borders.Weight = Microsoft.Office.Interop.Excel.XlBorderWeight.xlThin;
                //    usedRange.Borders.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Black);

                //    workbook.Save();
                //    workbook.Close(false);
                //    excelApp.Quit();

                //    System.Diagnostics.Process.Start(fileName);
               // }
                ExportFlexGridToExcel();
            }

            if (CmbPrint.Text == "Export To CSV")
            {
                DataTable Exp1 = Bl.SelectInvoiceDetailedRptNew(
                    TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text,
                    TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text,
                    "ExportCSV", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text,
                    CmpItemType.Text, "", ""
                );

                string filename = OpenSavefileDialog();
                if (filename != null)
                {
                    CSVUtlity.ToCSV(Exp1, filename);
                }
            }
        }

        private string OpenSavefileDialog()
        {
            string Filename = null;
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            //saveFileDialog.Filter = "Excel|*.xls";
            saveFileDialog.Filter = "csv File|*.csv";
            saveFileDialog.Title = "Save Report";
            DialogResult dialogResult = saveFileDialog.ShowDialog();

            if (dialogResult == DialogResult.OK)
            {
                Filename = saveFileDialog.FileName;

            }

            return Filename;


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
            TxtBussinessVertical.Clear();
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
                            label13.Visible = false;
                            TxtBussinessVertical.Visible = false;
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
                label13.Visible = true;
                TxtBussinessVertical.Visible = true;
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
                DtTally.Rows.Clear();
                TxtProdCode.Visible = true;
                TxtProdName.Visible = true;
                label5.Visible = true;
                CmbInvType.SelectedIndex = -1;
                GrdInv.Rows = 1;
                TxtLocationCode.Clear();
                TxtBussinessVertical.Clear();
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
                TxtBussinessVertical.Clear();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        private void TxtCostCenter_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (CmbInvType.Text != "")
                //{
                Callsearch("Costcenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        private void TxtCostCenter_KeyDown(object sender, KeyEventArgs e)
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
                        Callsearch("Costcenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        private void TxtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbTally.Checked == false)
                {
                    //if (CmbInvType.Text == "")
                    //{
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Costcenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        private void TxtB_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        private void TxtBussinessVertical_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BussinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        private void TxtBussinessVertical_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("BussinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRptNew");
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

        public void LoadReport3()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 38;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "CancelDetailed", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, TxtCostCenter.Text, TxtBussinessVertical.Text);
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
                    GrdInv[0, 31] = "Weight Qty";
                    GrdInv[0, 32] = "Item Weight";
                    GrdInv[0, 33] = "HSN CODE";
                    GrdInv[0, 34] = "Remarks";
                    GrdInv[0, 35] = "Cost Center";
                    GrdInv[0, 36] = "Bussiness Vertical";
                    GrdInv[0, 37] = "Reason";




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
                    GrdInv.set_ColWidth(32, 200);
                    GrdInv.set_ColWidth(33, 200);
                    GrdInv.set_ColWidth(34, 200);
                    GrdInv.set_ColWidth(36, 100);
                    GrdInv.set_ColWidth(37, 100);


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
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["GstPer"];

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
                        GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["WeightQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["ItemWeight"].ToString();
                        GrdInv[GrdInv.Rows - 1, 33] = dtM.Rows[i]["TariffNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 34] = dtM.Rows[i]["Remarks"].ToString();
                        GrdInv[GrdInv.Rows - 1, 35] = dtM.Rows[i]["CostCenter"].ToString();
                        GrdInv[GrdInv.Rows - 1, 36] = dtM.Rows[i]["BusinessVertical"].ToString();
                        GrdInv[GrdInv.Rows - 1, 37] = dtM.Rows[i]["Reason"].ToString();
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 11; c < 33; c++)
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

        public void ExportInvoiceCancel()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 29;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, MdlAuto.StrAccYear, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "ExportInvoiceCancel", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, "", "", "");
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Export Invoice No";
                    GrdInv[0, 1] = "Export Invoice Dt";
                    GrdInv[0, 2] = "Voucher Type";
                    GrdInv[0, 3] = "Customer Code";
                    GrdInv[0, 4] = "Customer Name";
                    GrdInv[0, 5] = "Part No";
                    GrdInv[0, 6] = "Part Name";
                    GrdInv[0, 7] = "Customer Part No";
                    GrdInv[0, 8] = "Wo no";
                    GrdInv[0, 9] = "Wo date";
                    GrdInv[0, 10] = "IEC No";
                    GrdInv[0, 11] = "Qty";
                    GrdInv[0, 12] = "Basic Rate";
                    GrdInv[0, 13] = "Amount";
                    GrdInv[0, 14] = "Packing Rate";
                    GrdInv[0, 15] = "Packing Amount";
                    GrdInv[0, 16] = "Frieght Rate";
                    GrdInv[0, 17] = "Frieght Amount";
                    GrdInv[0, 18] = "Tax Per";
                    GrdInv[0, 19] = "CGST Per";
                    GrdInv[0, 20] = "CGST Amount";
                    GrdInv[0, 21] = "SGST Per";
                    GrdInv[0, 22] = "SGST Amount";
                    GrdInv[0, 23] = "IGST Per";
                    GrdInv[0, 24] = "IGST Amount";
                    GrdInv[0, 25] = "Insurance Rate";
                    GrdInv[0, 26] = "Insurance Amount";
                    GrdInv[0, 27] = "Total Amount";
                    GrdInv[0, 28] = "Reason";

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
                    GrdInv.set_ColWidth(22, 150);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 150);
                    GrdInv.set_ColWidth(26, 150);
                    GrdInv.set_ColWidth(27, 150);
                    GrdInv.set_ColWidth(28, 150);


                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["ExportInvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["PartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartName"].ToString();

                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["Wono"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["Wodt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["IECno"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Qty"];
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["Rate"];
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["TotalINR"];
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["PackRate"];
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["PackAmount"];
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["FrieghtRate"];
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["FrieghtAmount"];
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["TaxPer"];

                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["CGSTPer"];
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["CGSTAmount"];

                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["SGSTPer"];
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["SGSTAmount"];

                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["IGSTPer"];

                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["IGSTAmount"];
                        GrdInv[GrdInv.Rows - 1, 25] = Math.Round(Convert.ToDouble(dtM.Rows[i]["InsuranceRate"]), 2);

                        GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["InsuranceAmount"];
                        GrdInv[GrdInv.Rows - 1, 27] = Math.Round(Convert.ToDouble(dtM.Rows[i]["TotalAmount"]), 2);
                        GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["CancelReason"];

                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 11; c < 28; c++)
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
        //GokulAutotech
        public void GokulAutotech()
        {
            try
            {
                DtTally.Rows.Clear();
                GrdInv.Rows = 1;
                GrdInv.Cols = 0;
                GrdInv.Cols = 24;
                GrdInv.FixedRows = 1;
                GrdInv.FixedCols = 1;
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtL1 = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "GokulAutoTech", TxtCatCode.Text, TxtSalesType.Text, TxtContractType.Text, CmpItemType.Text, "", "");
                if (dtL1.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                    //GrdInv.DataSource = DtTally;
                    SW.SWRowHeaderNoComp(GrdInv);
                    GrdInv.AutoSizeCols();
                    GrdInv[0, 0] = "SL.NO";
                    GrdInv[0, 1] = "VCH Type";
                    GrdInv[0, 2] = "Date";

                    GrdInv[0, 3] = "Bill No";
                    GrdInv[0, 4] = "Customer Name";
                    GrdInv[0, 5] = "Customer Type";
                    GrdInv[0, 6] = "GST IN";

                    GrdInv[0, 7] = "Place Of Supply";
                    GrdInv[0, 8] = "HSN/SAC";
                    GrdInv[0, 9] = "Description";

                    GrdInv[0, 10] = "UOM";
                    GrdInv[0, 11] = "Tax %";
                    GrdInv[0, 12] = "Quantity Or Kgs";
                    GrdInv[0, 13] = "Rate";
                    GrdInv[0, 14] = "Amount";
                    GrdInv[0, 15] = "Salse Ledger Name";
                   
                    GrdInv[0, 16] = "SGST";
                    GrdInv[0, 17] = "CGST";
                    GrdInv[0, 18] = "IGST";
                    
                    GrdInv[0, 19] = "TCS Per";
                    GrdInv[0, 20] = "TCS Amount";
                    GrdInv[0, 21] = "Total";
                    GrdInv[0, 22] = "Rounded Off";
                    //GrdInv[0, 18] = "AmorLessAmt";
                    GrdInv[0, 23] = "VCH Total";
                    //GrdInv[0, 22] = "NetAmount";
                    //GrdInv[0, 23] = "RoundOff";
                    //GrdInv[0, 24] = "Round";

                    GrdInv.set_ColHidden(0, true);


                    ////GrdInv.OutlineCol = 0;
                    //GrdInv.set_ColWidth(0, 200);
                    //GrdInv.set_ColWidth(1, 100);
                    //GrdInv.set_ColWidth(2, 150);
                    //GrdInv.set_ColWidth(3, 200);
                    GrdInv.set_ColWidth(4, 200);
                    //GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 200);
                    //GrdInv.set_ColWidth(7, 150);
                    //GrdInv.set_ColWidth(8, 200);
                    GrdInv.set_ColWidth(9, 250);
                    //GrdInv.set_ColWidth(10, 100);
                    //GrdInv.set_ColWidth(11, 100);
                    //GrdInv.set_ColWidth(12, 100);
                    //GrdInv.set_ColWidth(13, 100);
                    //GrdInv.set_ColWidth(14, 120);
                    GrdInv.set_ColWidth(15, 200);
                    //GrdInv.set_ColWidth(16, 100);
                    //GrdInv.set_ColWidth(17, 100);
                    //GrdInv.set_ColWidth(18, 100);
                    //GrdInv.set_ColWidth(19, 100);
                    //GrdInv.set_ColWidth(20, 100);
                    //GrdInv.set_ColWidth(21, 100);
                    //GrdInv.set_ColWidth(22, 100);
                    //GrdInv.set_ColWidth(23, 100);
                    //GrdInv.set_ColWidth(24, 100);
                    ////GrdInv.set_ColWidth(22, 100);


                    int j = 0;
                    for (int i = 0; i < dtL1.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                       // GrdInv[GrdInv.Rows - 1, 0] = dtL1.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtL1.Rows[i]["VCHType"].ToString();

                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToString(dtL1.Rows[i]["BillDate"]);
                        GrdInv[GrdInv.Rows - 1, 3] = dtL1.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dtL1.Rows[i]["CustName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtL1.Rows[i]["CustomerType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtL1.Rows[i]["GSTIN"].ToString();

                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToString(dtL1.Rows[i]["PlaceOfSupply"]);
                        GrdInv[GrdInv.Rows - 1, 8] = Convert.ToString(dtL1.Rows[i]["Hsncode"]);
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToString(dtL1.Rows[i]["ITEMNAME"]);

                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToString(dtL1.Rows[i]["UOM"]);
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToString(dtL1.Rows[i]["Tax"]);
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtL1.Rows[i]["QTY"]);
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtL1.Rows[i]["BASICRATE"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Amount"]);
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToString(dtL1.Rows[i]["SalesLedgerName"]);
                       
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtL1.Rows[i]["SGSTAmount"]);
                        //GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtL1.Rows[i]["Freight"]);
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtL1.Rows[i]["CGSTAmount"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["IGSTAmount"]);
                       
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToString(dtL1.Rows[i]["TCSPer"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToString(dtL1.Rows[i]["TCSAmount"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtL1.Rows[i]["Total"]);
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtL1.Rows[i]["RoundOff"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtL1.Rows[i]["AMORLESSAMT"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtL1.Rows[i]["VCHTotal"]);
                        j++;
                    }
                   
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 12; c <= 23; c++)
                    {
                        if (c != 19)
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
    }
}
