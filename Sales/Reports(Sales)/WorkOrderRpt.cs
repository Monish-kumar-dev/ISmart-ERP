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
    public partial class WorkOrderRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public WorkOrderRpt()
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
           Wo.Visible = true;
           //GrdInv.RowCount = 2;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                       
                    case "Location":
                        if (CmbRptType.Text == "WorkOrder")
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_CustPo1Hd a,Tbl_Location  b where a.LocationCode=b.LocationCode and a.accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbRptType.Text == "WorkOrderAmendment")
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_WoAmdHd a,Tbl_Location  b where a.LocationCode=b.LocationCode and a.accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                            break;

                    case "Customer":
                            if (CmbRptType.Text == "WorkOrder")
                            {
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    string str1 = "select distinct  A.CustomerCode,c.CustomerName,c.Branch  from Tbl_CustPo1Hd A, Tbl_CustPo1Dt B,Tbl_CustomerHt c  where a.WoNo=b.WoNo and a.CustomerCode=c.CustomerCode and  a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                                    if (TxtLocationCode.Text != " ")
                                    {
                                        str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }
                                    if (TxtProdCode.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "b.PartNo=" + "'" + TxtProdCode.Text + "'";
                                    }
                                    if (TxtInvoiceNo.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtInvoiceNo.Text + "'";
                                    }
                                    if (CmbInvType.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.PoType=" + "'" + CmbInvType.Text + "'";
                                    }
                                    if (CmbContractType.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                                    }
                                    if (CmbSalesType.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                                    }
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "c.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    if (CmbTypeofMode.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                                    }
                                    SW.SWComSearch(str1, "Customer", "a.CustomerCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "c.Branch", "Branch", "", "", "", "", "", "", "", "", "", 0, "");

                                    //if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct  A.CustomerCode,c.CustomerName from Tbl_CustPo1Hd A, Tbl_CustPo1Dt B,Tbl_CustomerHt c  where a.WoNo=b.WoNo and a.CustomerCode=c.CustomerCode and  a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.PoType='" + CmbInvType.Text + "' and a.ContractType='" + CmbContractType.Text + "' and a.SalesType='" + CmbSalesType.Text + "'", "Customer", "a.CustomerCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                    //else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct  A.CustomerCode,c.CustomerName from Tbl_CustPo1Hd A, Tbl_CustPo1Dt B,Tbl_CustomerHt c  where a.WoNo=b.WoNo and a.CustomerCode=c.CustomerCode  and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "' and  b.PartNo='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and a.PoType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                    //else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct  A.CustomerCode,c.CustomerName from Tbl_CustPo1Hd A, Tbl_CustPo1Dt B,Tbl_CustomerHt c  where a.WoNo=b.WoNo and a.CustomerCode=c.CustomerCode  and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "' and a.invoiceno='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and a.PoType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                    //else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct  A.CustomerCode,c.CustomerName from Tbl_CustPo1Hd A, Tbl_CustPo1Dt B,Tbl_CustomerHt c  where a.WoNo=b.WoNo and a.CustomerCode=c.CustomerCode and b.PartNo='" + TxtProdCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.PoType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                }
                            }
                            else if (CmbRptType.Text == "WorkOrderAmendment")
                            {
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    string str = " select distinct  A.CustomerCode,c.CustomerName,c.Branch from Tbl_WoAmdHd A, Tbl_WoAmdDt B,Tbl_CustomerHt c  where a.WoAmendmentNo=b.WoAmendmentNo and a.CustomerCode=c.CustomerCode and  a.AmendmentDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and   a.AccYear ='" + MdlAuto.StrAccYear + "' and a.PoType='" + CmbInvType.Text + "'";

                                    if (TxtLocationCode.Text != "")
                                    {
                                        str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }
                                    if (TxtInvoiceNo.Text != "")
                                    {
                                        str = str + "and" + " " + "a.WoAmendmentNo=" + "'" + TxtInvoiceNo.Text + "'";
                                    }
                                    if (TxtProdCode.Text != "")
                                    {
                                        str = str + "and" + " " + "b.PartNo=" + "'" + TxtProdCode.Text + "'";
                                    }
                                    if (CmbContractType.Text != "")
                                    {
                                        str = str + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                                    }
                                    if (CmbSalesType.Text != "")
                                    {
                                        str = str + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                                    }
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        str = str + "and" + " " + "c.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    if (CmbTypeofMode.Text != "")
                                    {
                                        str = str + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                                    }
                                    SW.SWComSearch(str, "Customer", "a.CustomerCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "c.Branch", "Branch", "", " ", "", " ", "", "", "", "", "", 0, "");

                                }
                            }
                        
                       break;

                    case "Invoice":

                       if (CmbRptType.Text == "WorkOrder")
                       {
                           string str1 = "select distinct a.WoNo,a.WoDate,a.CustomerCode,c.CustomerName,c.Branch,a.CustPoNo  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_CustomerHt c where a.WoNo=b.WoNo and a.CustomerCode=c.CustomerCode and a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                           if (TxtLocationCode.Text != " ")
                           {
                               str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                           }
                           if (TxtProdCode.Text != "")
                           {
                               str1 = str1 + "and" + " " + "b.PartNo=" + "'" + TxtProdCode.Text + "'";
                           }
                           if (TxtCustCode.Text != "")
                           {
                               str1 = str1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                           }
                           if (CmbInvType.Text != "")
                           {
                               str1 = str1 + "and" + " " + "a.PoType=" + "'" + CmbInvType.Text + "'";
                           }
                           if (CmbContractType.Text != "")
                           {
                               str1 = str1 + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                           }
                           if (CmbSalesType.Text != "")
                           {
                               str1 = str1 + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                           }
                           if (TxtBussinessVertical.Text != "")
                           {
                               str1 = str1 + "and" + " " + "c.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                           }
                           if (CmbTypeofMode.Text != "")
                           {
                               str1 = str1 + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                           }
                           SW.SWComSearch(str1, "Invoice", "a.WoNo", "a.WoDate", this, "where", "Wo No", "Wo Date", "Desc", "a.CustomerCode", "Customer Code", "c.CustomerName", "Custome Name", "c.Branch ", "Branch", "a.CustPoNo", "Customer PoNo", "", "", "", 0, "");

                           //if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                           //{
                           //    SW.SWComSearch("select distinct a.WoNo,WoDate  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b where a.WoNo=b.WoNo and a.PoType='" + CmbInvType.Text + "' and a.CustomerCode= '" + TxtCustCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and b.PartNo= '" + TxtProdCode.Text + "' and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.WoNo", "a.WoDate", this, "where", "Work Order No", "Work Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           //}
                           //else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                           //{
                           //    SW.SWComSearch("select distinct WoNo,WoDate  from Tbl_CustPo1Hd where PoType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "WoNo", "WoDate", this, "where", "Work Order No", "Work Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           //}
                           //else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                           //{
                           //    SW.SWComSearch("select distinct WoNo,WoDate  from Tbl_CustPo1Hd where PoType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "WoNo", "WoDate", this, "where", "Work Order No", "Work Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           //}
                           //else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                           //{
                           //    SW.SWComSearch("select distinct a.WoNo,WoDate  from Tbl_CustPo1Hd a, Tbl_CustPo1Dt b where a.WoNo=b.WoNo and a.PoType='" + CmbInvType.Text + "' and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and b.PartNo= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.WoNo", "WoDate", this, "where", "Work Order No", "Work Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           //}
                       }
                       else if (CmbRptType.Text == "WorkOrderAmendment")
                       {
                           string str = "select distinct a.WoAmendmentNo,AmendmentDate,a.CustomerCode,c.CustomerName,c.Branch  from Tbl_WoAmdHd a,Tbl_WoAmdDt b,Tbl_CustomerHt c where a.WoAmendmentNo=b.WoAmendmentNo and  a.CustomerCode=c.CustomerCode and a.PoType='" + CmbInvType.Text + "'  and a.AmendmentDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccYear ='" + MdlAuto.StrAccYear + " '";

                           if (TxtLocationCode.Text != "")
                           {
                               str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                           }
                           if (TxtCustCode.Text != "")
                           {
                               str = str + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                           }
                           if (TxtProdCode.Text != "")
                           {
                               str = str + "and" + " " + "b.PartNo=" + "'" + TxtProdCode.Text + "'";
                           }
                           if (CmbContractType.Text != "")
                           {
                               str = str + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                           }
                           if (CmbSalesType.Text != "")
                           {
                               str = str + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                           }
                           if (TxtBussinessVertical.Text != "")
                           {
                               str = str + "and" + " " + "c.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                           }
                           if (CmbTypeofMode.Text != "")
                           {
                               str = str + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                           }
                           SW.SWComSearch(str, "Invoice", "a.WoAmendmentNo", "a.AmendmentDate", this, "where", "Work order Amendment No", "Work order Amendment Date", "Desc", "a.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "c.Branch", "Branch", "", "", "", "", "", 0, "");
                       }

                       break;

                       

                    case "Product":
                            if (CmbRptType.Text == "WorkOrder")
                            {

                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    string str1 = "select distinct b.PartNo,c.CustomerPartNo,b.PartName  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_ItemHd c,Tbl_CustomerHt d  where a.WoNo = b.WoNo and b.PartNo=c.ItemCode and a.CustomerCode=d.CustomerCode and a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                                    if (TxtLocationCode.Text != " ")
                                    {
                                        str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }
                                    if (TxtInvoiceNo.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtInvoiceNo.Text + "'";
                                    }
                                    if (TxtCustCode.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                    }
                                    if (CmbInvType.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.PoType=" + "'" + CmbInvType.Text + "'";
                                    }
                                    if (CmbContractType.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                                    }
                                    if (CmbSalesType.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                                    }
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "d.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    if (CmbTypeofMode.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                                    }
                                    SW.SWComSearch(str1, "Product", "b.PartNo", "c.CustomerPartNo", this, "where", "Part No", "Customer Part No", "Desc", "b.PartName", "Part Name", "", " ", "", " ", "", "", "", "", "", 0, "");
                                   // SW.SWComSearch(str1, "Product", "b.PartNo", "c.CustomerPartNo", this, "where", "Wo No", "Wo Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                                    //if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct b.PartNo,c.CustomerPartNo,b.PartName  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_ItemHd c  where a.WoNo = b.WoNo and b.PartNo=c.ItemCode   and a.PoType='" + CmbInvType.Text + "' and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.PartNo", "C.CustomerPartNo", this, "where", "Part No", "Customer PartNo", "Asc", "b.PartName", "PartName", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                    //else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct b.PartNo,c.CustomerPartNo,b.PartName  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_ItemHd c  where a.WoNo = b.WoNo and b.PartNo=c.ItemCode  and a.PoType='" + CmbInvType.Text + "' and a.CustomerCode= '" + TxtCustCode.Text + "'and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.PartNo", "C.CustomerPartNo", this, "where", "Part No", "Customer PartNo", "Asc", "b.PartName", "PartName", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                    //else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct b.PartNo,c.CustomerPartNo,b.PartName  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_ItemHd c  where a.WoNo = b.WoNo and b.PartNo=c.ItemCode and   a.PoType='" + CmbInvType.Text + "' and a.WoNo= '" + TxtInvoiceNo.Text + "' and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.PartNo", "C.CustomerPartNo", this, "where", "Part No", "Customer PartNo", "Asc", "b.PartName", "PartName", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}
                                    //else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                    //{
                                    //    SW.SWComSearch("select distinct b.PartNo,c.CustomerPartNo,b.PartName  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_ItemHd c  where a.WoNo = b.WoNo and b.PartNo=c.ItemCode  and a.PoType='" + CmbInvType.Text + "' and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.CustomerCode= '" + TxtCustCode.Text + "' and a.WoNo= '" + TxtInvoiceNo.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode= '" + TxtLocationCode.Text + "'", "Product", "b.PartNo", "C.CustomerPartNo", this, "where", "Part No", "Customer PartNo", "Asc", "b.PartName", "PartName", "", "", "", "", "", "", "", "", "", 0, "");
                                    //}

                                }
                            }
                            else if (CmbRptType.Text == "WorkOrderAmendment")
                            {
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {

                                    string str = "select distinct b.PartNo,c.CustomerPartNo,b.PartName  from Tbl_WoAmdHd a,Tbl_WoAmdDt b,Tbl_ItemHd c,Tbl_CustomerHt d  where a.WoAmendmentNo = b.WoAmendmentNo and b.PartNo=c.ItemCode   and a.CustomerCode=d.CustomerCode and a.PoType='" + CmbInvType.Text + "'  and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'";

                                    if (TxtLocationCode.Text != "")
                                    {
                                        str = str + " and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }
                                    if (TxtCustCode.Text != "")
                                    {
                                        str = str + " and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                    }
                                    if (TxtInvoiceNo.Text != "")
                                    {
                                        str = str + " and" + " " + "a.WoAmendmentNo=" + "'" + TxtInvoiceNo.Text + "'";
                                    }
                                    if (CmbContractType.Text != "")
                                    {
                                        str = str + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                                    }
                                    if (CmbSalesType.Text != "")
                                    {
                                        str = str + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                                    }
                                    if (TxtBussinessVertical.Text != "")
                                    {
                                        str = str + " and" + " " + "d.BusinessVertical=" + "'" + TxtBussinessVertical.Text + "'";
                                    }
                                    if (CmbTypeofMode.Text != "")
                                    {
                                        str = str + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                                    }
                                    SW.SWComSearch(str, "Product", "b.PartNo", "c.CustomerPartNo", this, "where", "Part No", "Customer Part No", "Desc", "b.PartName", "Part Name", "", " ", "", " ", "", "", "", "", "", 0, "");
                                }
                            }
                        
                         break;

                    case "BusinessVertical":
                         if (CmbRptType.Text == "WorkOrder")
                         {

                             if (TxtFrom.Text != "" && TxtTo.Text != "")
                             {
                                 string str1 = "select distinct d.BusinessVertical  from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b,Tbl_ItemHd c,Tbl_CustomerHt d  where a.WoNo = b.WoNo and b.PartNo=c.ItemCode and a.CustomerCode=d.CustomerCode and a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                                 if (TxtLocationCode.Text != " ")
                                 {
                                     str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                 }
                                 if (TxtInvoiceNo.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtInvoiceNo.Text + "'";
                                 }
                                 if (TxtCustCode.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                 }
                                 if (CmbInvType.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "a.PoType=" + "'" + CmbInvType.Text + "'";
                                 }
                                 if (CmbContractType.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                                 }
                                 if (CmbSalesType.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                                 }
                                 if (TxtProdCode.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "b.PartNo=" + "'" + TxtProdCode.Text + "'";
                                 }
                                 if (CmbTypeofMode.Text != "")
                                 {
                                     str1 = str1 + "and" + " " + "a.TypeofMode=" + "'" + CmbTypeofMode.Text + "'";
                                 }
                                 SW.SWComSearch(str1, "BusinessVertical", "d.BusinessVertical", "", this, "where", "Business Vertical", "", "Desc", "", "", "", " ", "", " ", "", "", "", "", "", 0, "");
                                 

                             }
                         }
                         else if (CmbRptType.Text == "WorkOrderAmendment")
                         {
                             if (TxtFrom.Text != "" && TxtTo.Text != "")
                             {

                                 string str = "select distinct d.BusinessVertical  from Tbl_WoAmdHd a,Tbl_WoAmdDt b,Tbl_ItemHd c,Tbl_CustomerHt d  where a.WoAmendmentNo = b.WoAmendmentNo and b.PartNo=c.ItemCode   and a.CustomerCode=d.CustomerCode and a.PoType='" + CmbInvType.Text + "'  and a.WoDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'";

                                 if (TxtLocationCode.Text != "")
                                 {
                                     str = str + " and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                 }
                                 if (TxtCustCode.Text != "")
                                 {
                                     str = str + " and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                 }
                                 if (TxtInvoiceNo.Text != "")
                                 {
                                     str = str + " and" + " " + "a.WoAmendmentNo=" + "'" + TxtInvoiceNo.Text + "'";
                                 }
                                 if (CmbContractType.Text != "")
                                 {
                                     str = str + "and" + " " + "a.ContractType=" + "'" + CmbContractType.Text + "'";
                                 }
                                 if (CmbSalesType.Text != "")
                                 {
                                     str = str + "and" + " " + "a.SalesType=" + "'" + CmbSalesType.Text + "'";
                                 }
                                 if (TxtProdCode.Text != "")
                                 {
                                     str = str + " and" + " " + "b.PartNo=" + "'" + TxtProdCode.Text + "'";
                                 }
                                 SW.SWComSearch(str, "BusinessVertical", "d.BusinessVertical", "", this, "where", "Bussiness Vertical", "", "Desc", "", "", "", " ", "", " ", "", "", "", "", "", 0, "");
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

                    case "BusinessVertical":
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
                    if (CmbInvType.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
            CmbInvType.SelectedIndex = -1;
            CmbRptType.SelectedIndex = -1;
            CmbSalesType.SelectedIndex = -1;
            CmbContractType.SelectedIndex = -1;
          //  lblsaretno.Visible = false;
            Wo.Visible = true;
            Woamd.Visible = false;

        }
       
        public void LoadReport1()
        {
            try
            {
                if (CmbRptType.Text == "WorkOrder")
                {
                    GrdInv.Cols = 32;
                    GrdInv.Rows = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "WorkOrderDetailed","",CmbSalesType.Text,CmbContractType.Text,CmbTypeofMode.Text,"",TxtBussinessVertical.Text);
                    if (dtM.Rows.Count > 0)
                    {
                        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdInv.AllowDragging = AllowDraggingEnum.Both;
                        GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                        GrdInv[0, 0] = "SINO";
                        GrdInv[0, 1] = "Workorder No";
                        GrdInv[0, 2] = "Workorder Date";
                        GrdInv[0, 3] = "Customer Code";
                        GrdInv[0, 4] = "Customer Name";
                        GrdInv[0, 5] = "Customer PoNo";
                        GrdInv[0, 6] = "Customer PoDate";
                        GrdInv[0, 7] = "Workorder Type";
                        GrdInv[0, 8] = "Part No";
                        GrdInv[0, 9] = "Customer PartNo";
                        GrdInv[0, 10] = "Part Name";
                        GrdInv[0, 11] = "Quatity";
                        GrdInv[0, 12] = "UOM";
                        GrdInv[0, 13] = "Rate";
                        GrdInv[0, 14] = "Amount";
                        GrdInv[0, 15] = "Amort Rate";
                        GrdInv[0, 16] = "Amort Amont";
                        GrdInv[0, 17] = "GST%";
                        GrdInv[0, 18] = "CGST%";
                        GrdInv[0, 19] = "CGST Amt";
                        GrdInv[0, 20] = "SGST%";
                        GrdInv[0, 21] = "SGST Amt";
                        GrdInv[0, 22] = "IGST%";
                        GrdInv[0, 23] = "IGST Amt";
                        GrdInv[0, 24] = "Packing(%)";
                        GrdInv[0, 25] = "Packing Amt";
                        GrdInv[0, 26] = "Freight(%)";
                        GrdInv[0, 27] = "Freight Amt";
                        GrdInv[0, 28] = "Total Amount";
                        GrdInv[0, 29] = "Bussiness Vertical";
                        GrdInv[0, 30] = "Sales Type";
                        GrdInv[0, 31] = "Hsn No";
                        //GrdInv.OutlineCol = 0;
                        GrdInv.set_ColWidth(0, 100);
                        GrdInv.set_ColWidth(1, 200);
                        GrdInv.set_ColWidth(2, 110);
                        GrdInv.set_ColWidth(3, 150);
                        GrdInv.set_ColWidth(4, 200);
                        GrdInv.set_ColWidth(5, 180);
                        GrdInv.set_ColWidth(6, 110);
                        GrdInv.set_ColWidth(7, 150);
                        GrdInv.set_ColWidth(8, 120);
                        GrdInv.set_ColWidth(9, 110);
                        GrdInv.set_ColWidth(10, 200);
                        GrdInv.set_ColWidth(11, 100);
                        GrdInv.set_ColWidth(12, 100);
                        GrdInv.set_ColWidth(13, 100);
                        GrdInv.set_ColWidth(14, 100);
                        GrdInv.set_ColWidth(15, 100);
                        GrdInv.set_ColWidth(16, 100);
                        GrdInv.set_ColWidth(17, 100);
                        GrdInv.set_ColWidth(18, 100);
                        GrdInv.set_ColWidth(19, 120);
                        GrdInv.set_ColWidth(20, 120);
                        GrdInv.set_ColWidth(21, 120);
                        GrdInv.set_ColWidth(22, 120);
                        GrdInv.set_ColWidth(23, 120);
                        GrdInv.set_ColWidth(24, 120);
                        GrdInv.set_ColWidth(25, 120);
                        GrdInv.set_ColWidth(26, 120);
                        GrdInv.set_ColWidth(27, 120);
                        GrdInv.set_ColWidth(28, 120);
                        GrdInv.set_ColWidth(29, 120);
                        GrdInv.set_ColWidth(30, 120);
                        GrdInv.set_ColWidth(31, 120);

                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdInv.Rows = GrdInv.Rows + 1;
                            GrdInv[GrdInv.Rows - 1, 0] = i+1;
                            GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["WoNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["CustPoNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 6] = Convert.ToDateTime(dtM.Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["PoType"].ToString();
                            GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["PartNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["CustomerPartNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["PartName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Qty"];
                            GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["UOM"];
                            GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["Rate"];
                            GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["Amount"];
                            GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["AmorRate"];
                            GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["AmorAmount"];
                            GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["GSTPER"];
                            GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["CGSTPER"];
                            GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["CGSTAmount"].ToString();
                            GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["SGSTPER"];
                            GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["SGSTAmount"];
                            GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["IGSTPER"];
                            GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["IGSTAmount"];
                            GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["PackPerQty"];
                            GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["PackAmount"];
                            GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["ForwardingPer"];
                            GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["ForwardingAmount"];
                            GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["TaxTotal"];
                            GrdInv[GrdInv.Rows - 1, 29] = dtM.Rows[i]["BusinessVertical"];
                            GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["SalesType1"];
                            GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["HSNNO"];

                            j++;
                        }

                        GrdInv.Subtotal(AggregateEnum.Clear);
                        for (int c = 14; c <= 28; c++)
                        {
                            if (c != 15 && c != 17  && c != 19 && c != 20 && c != 22 && c != 24 && c != 26)
                            {
                                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                            }
                        }
                        GrdInv.AutoSizeCols();

                    }
                }
                else if (CmbRptType.Text == "WorkOrderAmendment")
                {
                    GrdInv.Cols = 33;
                    GrdInv.Rows = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = Bl.SelectInvoiceDetailedRptNew(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "WorkOrderAmdDetailed", "", CmbSalesType.Text, CmbContractType.Text,"","",TxtBussinessVertical.Text);
                    if (dtM.Rows.Count > 0)
                    {
                        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdInv.AllowDragging = AllowDraggingEnum.Both;
                        GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                        GrdInv[0, 0] = "Workorder Amendment No";
                        GrdInv[0, 1] = "Workorder Amendment Date";
                        GrdInv[0, 2] = "Wo No";
                        GrdInv[0, 3] = "Wo Date";
                        GrdInv[0, 4] = "Customer Code";
                        GrdInv[0, 5] = "Customer Name";
                        GrdInv[0, 6] = "Customer PoNo";
                        GrdInv[0, 7] = "Customer PoDate";
                        GrdInv[0, 8] = "Workorder Type";
                        GrdInv[0, 9] = "Part No";
                        GrdInv[0, 10] = "Customer PartNo";
                        GrdInv[0, 11] = "Part Name";
                        GrdInv[0, 12] = "Order Quatity";
                        GrdInv[0, 13] = "Revised Quatity";
                        GrdInv[0, 14] = "UOM";
                        GrdInv[0, 15] = "Order Rate";
                        GrdInv[0, 16] = "Revised Rate";
                        GrdInv[0, 17] = "Amount";
                        GrdInv[0, 18] = "Amort Rate";
                        GrdInv[0, 19] = "Amort Amont";
                        GrdInv[0, 20] = "GST%";
                        GrdInv[0, 21] = "CGST%";
                        GrdInv[0, 22] = "CGST Amount";
                        GrdInv[0, 23] = "SGST%";
                        GrdInv[0, 24] = "SGST Amount";
                        GrdInv[0, 25] = "IGST%";
                        GrdInv[0, 26] = "IGST Amount";
                        GrdInv[0, 27] = "Packing(%)";
                        GrdInv[0, 28] = "Packing Amt";
                        GrdInv[0, 29] = "Forwarding(%)";
                        GrdInv[0, 30] = "Forwarding Amt";
                        GrdInv[0, 31] = "Total Amount";
                        GrdInv[0, 32] = "Bussiness Vertical";

                        //GrdInv.OutlineCol = 0;
                        GrdInv.set_ColWidth(0, 200);
                        GrdInv.set_ColWidth(1, 110);
                        GrdInv.set_ColWidth(2, 150);
                        GrdInv.set_ColWidth(3, 200);
                        GrdInv.set_ColWidth(4, 180);
                        GrdInv.set_ColWidth(5, 110);
                        GrdInv.set_ColWidth(6, 150);
                        GrdInv.set_ColWidth(7, 120);
                        GrdInv.set_ColWidth(8, 110);
                        GrdInv.set_ColWidth(9, 200);
                        GrdInv.set_ColWidth(10, 100);
                        GrdInv.set_ColWidth(11, 100);
                        GrdInv.set_ColWidth(12, 100);
                        GrdInv.set_ColWidth(13, 100);
                        GrdInv.set_ColWidth(14, 100);
                        GrdInv.set_ColWidth(15, 100);
                        GrdInv.set_ColWidth(16, 100);
                        GrdInv.set_ColWidth(17, 100);
                        GrdInv.set_ColWidth(18, 120);
                        GrdInv.set_ColWidth(19, 120);
                        GrdInv.set_ColWidth(20, 120);
                        GrdInv.set_ColWidth(21, 120);
                        GrdInv.set_ColWidth(22, 120);
                        GrdInv.set_ColWidth(23, 120);
                        GrdInv.set_ColWidth(24, 120);
                        GrdInv.set_ColWidth(25, 120);
                        GrdInv.set_ColWidth(26, 120);
                        GrdInv.set_ColWidth(27, 120);
                        GrdInv.set_ColWidth(28, 120);
                        GrdInv.set_ColWidth(29, 120);
                        GrdInv.set_ColWidth(30, 120);
                        GrdInv.set_ColWidth(31, 120);
                        GrdInv.set_ColWidth(32, 120);
                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdInv.Rows = GrdInv.Rows + 1;
                            GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["WoAmendmentNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["AmendmentDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["WoNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["CustomerName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["CustOrderNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", dtM.Rows[i]["CustOrderNo"].ToString())).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["PoType"].ToString();
                            GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["PartNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["CustomerPartNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["PartName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["OrderQty"];
                            GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["RevisedQty"];
                            GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["UOM"];
                            GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["OrderRate"];
                            GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["RevisedRate"];
                            GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["Amount"];
                            GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["AmorRate"].ToString();
                            GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["AmorAmount"];
                            GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["GSTPER"];
                            GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["CGSTPER"];
                            GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["CGSTAmount"];
                            GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["SGSTPER"];
                            GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["SGSTAmount"];
                            GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["IGSTPER"];
                            GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["IGSTAmount"];
                            GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["PFPer"];
                            GrdInv[GrdInv.Rows - 1, 28] = dtM.Rows[i]["PFAmt"];
                            GrdInv[GrdInv.Rows - 1, 29] = dtM.Rows[i]["ForwardingPer"];
                            GrdInv[GrdInv.Rows - 1, 30] = dtM.Rows[i]["ForwardingAmount"];
                            GrdInv[GrdInv.Rows - 1, 31] = dtM.Rows[i]["TaxTotal"];
                            GrdInv[GrdInv.Rows - 1, 32] = dtM.Rows[i]["BusinessVertical"];
                            j++;
                        }

                        GrdInv.Subtotal(AggregateEnum.Clear);
                        for (int c = 17; c <= 31; c++)
                        {
                            if (c != 18 && c != 20 && c != 22 && c != 23 && c != 25 && c != 27 && c != 29)
                            {
                                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                            }
                        }
                        GrdInv.AutoSizeCols();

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
                if (CmbRptType.Text != "")
                {
                    if (CmbInvType.Text != "")
                    {
                        LoadReport1();
                    }
                    else
                    {
                        MessageBox.Show("Choose the Work Order Type");
                    }
                }
                else
                {
                    MessageBox.Show("Choose the Report Type");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
           
        }

        private void TxtProdCode_TextChanged(object sender, EventArgs e)
        {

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

        private void CmbRptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRptType.Text == "WorkOrder")
            {
                Wo.Visible = true;
                Woamd.Visible = false;
            }
            else if (CmbRptType.Text == "WorkOrderAmendment")
            {
                Wo.Visible = false;
                Woamd.Visible = true;
            }
            else if (CmbRptType.Text == " ")
            {
                Wo.Visible = true;
                Woamd.Visible = false;
            }
        }

        private void TxtBussinessVertical_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("BusinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("BusinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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

        private void TxtBussinessVertical_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("BusinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkOrderRpt");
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
    }
}
