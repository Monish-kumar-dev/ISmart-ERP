using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using C1.Win.C1FlexGrid;
using System.Data;  

namespace SWOT_MFG
{
    public partial class FrmGateInward : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        // SqlConnection con;
        //  SqlCommand cmd;

        public FrmGateInward()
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //case "GateInward":
                //    SW.SWComSearch("select distinct InwardNo,InwardDate,vendorType,VendorName from Tbl_GateInward where AccYear='"+MdlAuto.StrAccYear+"'", "GateInward", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendortype", "Vendor Type", "VendorName", "Vendor Name", "", "", "", "", "", "", "", 0, "");
                //    break;

                case "Location":
                    SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Vender":
                    if (CmbVendorType.Text == "Customer" || CmbVendorType.Text == "Sales Return")
                    {
                        SW.SWComSearch("select distinct  CustomerCode,CustomerName  from Tbl_CustomerHt ", "Vender", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbVendorType.Text == "Returnable GRN" || CmbVendorType.Text == "Petty Cash")
                    {
                        SW.SWComSearch("select distinct  CustomerCode,CustomerName  from viwAllVendors ", "Vender", "CustomerCode", "CustomerName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbVendorType.Text == "Service Po")
                    {
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where Approval=1 ", "Vender", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbVendorType.Text == "")
                    {
                        SW.SWComSearch(" Select * from (select distinct  CustomerCode,CustomerName ,CustomerType from viwAllVendors  where CustomerType<>'') as a where 1=1", "Vender", "CustomerCode", "CustomerName", this, "where", "Vendor Code", "Vendor Name", "Desc", "CustomerType", "Vrndor Type", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where PartyType='" + CmbVendorType.Text + "' ", "Vender", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "Department":
                    SW.SWComSearch("select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster ", "Department", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "PONo":
                    ////if (CmbVendorType.Text == "Supplier" || CmbVendorType.Text == "Both")
                    ////{
                    ////    if (TxtVendorCode.Text != "")
                    ////    {
                    ////        Double schedule = Convert.ToDouble(SW.SWGet_Name("ChkSch", "Tbl_POSupplierHd", "SupCode", TxtVendorCode.Text));
                    ////        if (Convert.ToString(schedule) == "1")
                    ////        {

                    ////            SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "PONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                    ////        }
                    ////        else
                    ////        {
                    //// SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty from ViwPoGrnPnd a, viwitemdetails b Where a.Itemcode=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "PONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                    //SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty,a.ScheduleNo from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "PONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "a.ScheduleNo", "ScheduleNo", "", 0, "");

                    ////        }
                    ////    }


                    ////}
                    SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty,a.ScheduleNo from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and PlaceofDispatch='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "PONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "a.ScheduleNo", "ScheduleNo", "", 0, "");



                    break;
                case "ServicePONo":
                    SW.SWComSearch(" Select ServicePoNo,ServicePoDate,a.ServiceCode,ServiceName,a.OrdQty  from ViwServicePoPend a,Tbl_Service b where a.ServiceCode=b.ServiceCode and LocationCode='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "ServicePONo", "ServicePoNo", "ServicePoDate", this, "where", "ServicePo No", "ServicePo Date", "Desc", "a.ServiceCode", "Service Code", "b.ServiceName", "Service Name", "OrdQty", "Pending Qty", "", " ", "", "", "", 0, "");

                    break;
                case "DCNo":
                    if (CmbSubType.Text == "With Process")
                    {
                        if (Convert.ToString(GrdScInward.CurrentRow.Cells[0].Value) == "Scrap")
                        {
                            DataTable DT1 = BL.SelectGateInward(TxtVendorCode.Text, "DcCallNewScrap", "", "", TxtLocationCode.Text, "", "", "", "");
                            SW.SWComSearch("Select a.SubContPoNo,a.SubContPoDate,a.RetItemCode,a.CustomerPartNo,a.RetItemName,a.PndQty from ScGateinwardCallNew a Where 1=1 ", "DCNo", "a.SubContPoNo", "a.SubContPoDate", this, "Where", "DC No", "DC Date", "Desc", "a.RetItemCode", "Return Item Code", "a.CustomerPartNo", "Customer PartNo", "a.RetItemName", "Return Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                        }
                        else
                        {
                            //SW.SWComSearch("Select a.SubContPoNo,a.SubContPoDate,a.RetItemCode,a.CustomerPartNo,a.RetItemName,a.PndQty from viwSCGateInward a Where a.LocationCode='" + TxtLocationCode.Text + "' and a.SubContCode='" + TxtVendorCode.Text + "' ", "DCNo", "a.SubContPoNo", "a.SubContPoDate", this, "Where", "SCPO No", "SCPO Date", "Desc", "a.RetItemCode", "Return Item Code", "a.CustomerPartNo", "Customer PartNo", "a.RetItemName", "Return Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                            if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                            {
                                if (ChckSubAss.Checked == true)
                                {
                                    SW.SWComSearch("Select a.SubContPoNo,a.SubContPoDate,a.RetItemCode,a.CustomerPartNo,a.RetItemName,a.PndQty from viwSCGateInward a Where a.LocationCode='" + TxtLocationCode.Text + "' and a.SubContCode='" + TxtVendorCode.Text + "' ", "DCNo", "a.SubContPoNo", "a.SubContPoDate", this, "Where", "SCPO No", "SCPO Date", "Desc", "a.RetItemCode", "Return Item Code", "a.CustomerPartNo", "Customer PartNo", "a.RetItemName", "Return Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                                }
                                else
                                {
                                    DataTable DT1 = BL.SelectGateInward(TxtVendorCode.Text, "DcCallnew", "", "", TxtLocationCode.Text, "", "", "", "");
                                    SW.SWComSearch("Select a.SubContPoNo,a.SubContPoDate,a.RetItemCode,a.CustomerPartNo,a.RetItemName,a.PndQty from ScGateinwardCallNew a Where 1=1 ", "DCNo", "a.SubContPoNo", "a.SubContPoDate", this, "Where", "DC No", "DC Date", "Desc", "a.RetItemCode", "Return Item Code", "a.CustomerPartNo", "Customer PartNo", "a.RetItemName", "Return Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                                }

                            }
                            else
                            {
                                DataTable DT1 = BL.SelectGateInward(TxtVendorCode.Text, "DcCallnew", "", "", TxtLocationCode.Text, "", "", "", "");
                                SW.SWComSearch("Select a.SubContPoNo,a.SubContPoDate,a.RetItemCode,a.CustomerPartNo,a.RetItemName,a.PndQty from ScGateinwardCallNew a Where  a.AccYear in ('" + MdlAuto.StrAccYear + "',Convert(varchar(50),left('" + MdlAuto.StrAccYear + "',4)-1) +'-' + Convert(varchar(50),year(getdate())))  ", "DCNo", "a.SubContPoNo", "a.SubContPoDate", this, "Where", "DC No", "DC Date", "Desc", "a.RetItemCode", "Return Item Code", "a.CustomerPartNo", "Customer PartNo", "a.RetItemName", "Return Item Name", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                            }
                          
                        }

                    }
                    else if (CmbSubType.Text == "WithOut Process")
                    {
                        SW.SWComSearch("Select DcNo,DcDate,Itemcode,CustomerPartNo,ItemName,Qty from viwScStock where LocationCode='" + TxtLocationCode.Text + "' and ScCode='" + TxtVendorCode.Text + "' ", "DCNo", "DcNo", "DcDate", this, "Where", "DC No", "Dc Date", "Desc", "ItemCode", "Item Code", "CustomerPartNo", "Customer PartNo", "ItemName", "Item Name", "Qty", "Pending Qty", "", "", "", 0, "");
                    }
                    break;

                case "Item":
                    /// SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from Tbl_CustItemDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct b.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from ViwItemAllDetails b", "Item", "b.ItemCode", "b.ItemName", this, "", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                    break;
                case "RetDcItem":
                    if (CmbRetGrn.Text == "Against DC")
                    {
                        SW.SWComSearch("select distinct a.DcNo,a.DcDate,A.ItemCode,a.ItemName,b.CustomerPartNo,a.qty,a.jobcardno from ViwRetGrnPndGATE A  join viwitemallDetails b  on a.ItemCode=b.ItemCode where   SupplierCode='" + TxtVendorCode.Text + "' ", "RetDcItem", "a.DcNo", "a.DcDate", this, "where", "Dc No", "Dc Date", "Asc", "A.ItemCode", "Item Code", "b.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "a.qty", "Qty", "a.jobcardno", "jobcardno", "", 0, "");
                    }
                    else if (CmbRetGrn.Text == "Against GRN")
                    {
                        SW.SWComSearch("select distinct b.ItemCode,b.ItemName,b.CustomerPartNo,b.Uom from viwitemallDetails b where 1=1", "RetDcItem", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "b.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                    }
                    break;


                case "PurchaseBy":
                    SW.SWComSearch("Select EmployeeCode,EmployeeName from tbl_employeemaster where WorkingStatus='Active'", "PurchaseBy", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Part":
                    string Material = Convert.ToString(GrdCust.CurrentRow.Cells[0].Value);
                    SW.SWComSearch("select distinct A.PartCode,B.ItemName,b.CustomerPartNo from Tbl_BOMDt A,Tbl_ItemHd B where A.PartCode=B.ItemCode and A.MaterialCode='" + Material + "'", "Part", "A.PartCode", "B.ItemName", this, "where", "Part Code", "Part Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GateInward":
                    string str1 = "select distinct a.InwardNo,a.InwardDate from Tbl_GateInward a   where   a.AccYear='" + MdlAuto.StrAccYear + "'   and a.InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtSvendorType.Text != "Press F1 For Choose")
                    {
                        str1 = str1 + "and" + " " + "a.VendorType=" + "'" + TxtSvendorType.Text + "'";
                    }
                    if (TxtsVendorName.Text != "Press F1 For Choose")
                    {
                        str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtsVendorCode.Text + "'";
                    }

                    if (TxtsLocationName.Text != "Press F1 For Choose")
                    {
                        str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtslocationCode.Text + "'";
                    }
                    //if(TxtItemCode.Text != "Press F1 For Choose")
                    //{
                    //    str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //}

                    SW.SWComSearch(str1, "GateInward", "a.InwardNo", "a.InwardDate", this, "where", " Inward No", "Inward Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    break;
                case "GateInwardLocation":
                    string str2 = "select distinct a.LocationCode, b.LocationName from Tbl_GateInward A,tbl_Location b   where a.locationcode=b.locationCode  and a. AccYear='" + MdlAuto.StrAccYear + "'   and a.InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtSvendorType.Text != "Press F1 For Choose")
                    {
                        str2 = str2 + "and" + " " + "a.VendorType=" + "'" + TxtSvendorType.Text + "'";
                    }
                    if (TxtsVendorName.Text != "Press F1 For Choose")
                    {
                        str2 = str2 + "and" + " " + "a.VendorCode=" + "'" + TxtsVendorCode.Text + "'";
                    }

                    if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                    {
                        str2 = str2 + "and" + " " + "a.InwardNo=" + "'" + TxtSCostCenterCode.Text + "'";
                    }
                    //if (TxtItemCode.Text != "Press F1 For Choose")
                    //{
                    //    str2 = str2 + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //}

                    SW.SWComSearch(str2, "GateInwardLocation", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GateInwardType":
                    string str3 = "select distinct a.VendorType,a.VendorName from Tbl_GateInward A  where   a. AccYear='" + MdlAuto.StrAccYear + "'   and a.InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtsLocationName.Text != "Press F1 For Choose")
                    {
                        str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtslocationCode.Text + "'";
                    }
                    if (TxtsVendorName.Text != "Press F1 For Choose")
                    {
                        str3 = str3 + "and" + " " + "a.VendorCode=" + "'" + TxtsVendorCode.Text + "'";
                    }

                    if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                    {
                        str3 = str3 + "and" + " " + "a.InwardNo=" + "'" + TxtSCostCenterCode.Text + "'";
                    }
                    //if (TxtItemCode.Text != "Press F1 For Choose")
                    //{
                    //    str3 = str3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //}
                    SW.SWComSearch(str3, "GateInwardType", "a.VendorType", "a.VendorName", this, "where", "Vendor Type", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GateInwardVendor":
                    string str4 = "select distinct a.VendorCode,a.VendorName from Tbl_GateInward A where  a.AccYear='" + MdlAuto.StrAccYear + "'   and a.InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtsLocationName.Text != "Press F1 For Choose")
                    {
                        str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + TxtslocationCode.Text + "'";
                    }
                    if (TxtSvendorType.Text != "Press F1 For Choose")
                    {
                        str4 = str4 + "and" + " " + "a.VendorType=" + "'" + TxtSvendorType.Text + "'";
                    }

                    if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                    {
                        str4 = str4 + "and" + " " + "a.InwardNo=" + "'" + TxtSCostCenterCode.Text + "'";
                    }
                    //if (TxtItemCode.Text != "Press F1 For Choose")
                    //{
                    //    str4 = str4 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //}
                    SW.SWComSearch(str4, "GateInwardVendor", "a.VendorCode", "a.VendorName", this, "where", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GateInwardItemCode":

                    string str5 = "select InwardNo,InwardDate,ItemCode,ItemName,CustomerPartNo from (Select Distinct a.InwardNo,a.InwardDate,c.ItemCode,c.ItemName,c.CustomerPartNo,a.AccYear,a.LocationCode,a.VendorType,A.VendorCode    from Tbl_GateInward a join Tbl_SupGateInward b on a.InwardNo=b.InwardNo left join  ViwItemAllDetails c  on c.ItemCode = b.ItemCode union all Select Distinct a.InwardNo,a.InwardDate,c.ItemCode,c.ItemName,c.CustomerPartNo,a.AccYear,a.LocationCode,a.VendorType,A.VendorCode     from Tbl_GateInward a join Tbl_CustGateInward b on a.InwardNo=b.InwardNo left join  ViwItemAllDetails c  on c.ItemCode = b.ItemCode) as a where  a.AccYear='" + MdlAuto.StrAccYear + "'   and a.InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtsLocationName.Text != "Press F1 For Choose")
                    {
                        str5 = str5 + "and" + " " + "a.LocationCode=" + "'" + TxtslocationCode.Text + "'";
                    }
                    if (TxtSvendorType.Text != "Press F1 For Choose")
                    {
                        str5 = str5 + "and" + " " + "a.VendorType=" + "'" + TxtSvendorType.Text + "'";
                    }

                    if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                    {
                        str5 = str5 + "and" + " " + "a.InwardNo=" + "'" + TxtSCostCenterCode.Text + "'";
                    }
                    if (TxtsVendorName.Text != "Press F1 For Choose")
                    {
                        str5 = str5 + "and" + " " + "a.VendorCode=" + "'" + TxtsVendorCode.Text + "'";
                    }


                    SW.SWComSearch(str5, "GateInwardItemCode", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                    break;

                case "SelectPONo":
                    //SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty,a.ScheduleNo from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "SelectPONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "a.ScheduleNo", "ScheduleNo", "", 0, "");
                    SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty,a.ScheduleNo from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and PlaceofDispatch='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "SelectPONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "a.ScheduleNo", "ScheduleNo", "", 0, "");

                    break;
                case "SelectItemCode":
                    //SW.SWComSearch("Select a.PONo,a.PODate,a.ItemCode,b.CustomerPartNo,b.Itemname,a.PndQty,a.ScheduleNo from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "' ", "SelectPONo", "PONo", "PODate", this, "where", "Po No", "Po Date", "Desc", "a.ItemCode", "Item Code", "b.CustomerPartNo", "Customer PartNo", "B.ItemName", "Item Name", "a.PndQty", "Pending Qty", "a.ScheduleNo", "ScheduleNo", "", 0, "");
                    SW.SWComSearch("Select a.ItemCode,b.CustomerPartNo,b.Itemname from ViwPoGrnPndschedule a, viwitemdetails b Where a.Itemcode=b.ItemCode and PlaceofDispatch='" + TxtLocationCode.Text + "' and SupCode='" + TxtVendorCode.Text + "'  and a.PONo='" + TxtPoNo.Text + "' ",
                        "SelectItemCode", "a.ItemCode", "b.CustomerPartNo", this, "where", "Item Code", "Customer PartNo", "Desc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");

                    break;
            }
        }

        public void  ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CostCenter":
                    TxtSCostCenterCode.Text = FrmView.listvar;
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;

                    break;
                case "PurchaseBy":
                    TxtPurchaseByCode.Text = FrmView.listvar;
                    TxtPurchaseByName.Text = FrmView.ListSubVar;
                    break;
                case "Vender":


                    if (CmbVendorType.Text == "")
                    {
                        if (FrmView.ListSubVar1 == "CUSTOMER")
                        {
                            CmbVendorType.Text = "Customer";
                        }
                        else if (FrmView.ListSubVar1 == "SubContractor")
                        {
                            CmbVendorType.Text = "SubContractor";
                        }
                        else if (FrmView.ListSubVar1 == "Supplier")
                        {
                            CmbVendorType.Text = "Supplier";
                        }
                        else if (FrmView.ListSubVar1 == "Both")
                        {
                            CmbVendorType.Text = "Both";
                        }
                        else
                        {
                            CmbVendorType.Text = FrmView.ListSubVar1;
                        }
                    }

                    if (CmbVendorType.Text != "Returnable GRN")
                    {
                        TxtVendorCode.Text = FrmView.listvar;
                        TxtVendorName.Text = FrmView.ListSubVar;
                    }
                    else
                    {
                        if (CmbRetGrn.Text != "Against GRN")
                        {
                            DataTable Dt = new DataTable();
                            Dt = BL.SelectGateInward("", "CHECKRETVENDOR", FrmView.listvar, "", TxtLocationCode.Text, "", "", "", "");
                            if (Dt.Rows.Count > 0)
                            {

                                TxtVendorCode.Text = FrmView.listvar;
                                TxtVendorName.Text = FrmView.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Supplier" + " ' " + FrmView.ListSubVar + " ' " + "has no Pending", SW.strCompanyName);
                                return;
                            }
                        }
                        else
                        {
                            TxtVendorCode.Text = FrmView.listvar;
                            TxtVendorName.Text = FrmView.ListSubVar;
                        }
                    }
                    TxtDcNo.Clear();
                    TxtBillNo.Clear();
                    GrdSupplier.Rows.Clear();
                    GrdScInward.Rows.Clear();
                    GrdCust.Rows.Clear();
                    TxtLRNo.Clear();
                    TxtpersonName.Clear();
                    txtDeptName.Clear();
                    TxtVehicleNo.Clear();
                    TxtBillDate.Clear();
                    TxtDcDate.Clear();
                    break;
                case "GateInward":
                    TxtSCostCenterCode.Text = FrmView.listvar;
                    TxtSCostCenterCode.ForeColor = Color.Black;
                    break;
                case "GateInwardLocation":
                    TxtslocationCode.Text = FrmView.listvar;
                    TxtsLocationName.Text = FrmView.ListSubVar;
                    TxtsLocationName.ForeColor = Color.Black;
                    break;
                case "GateInwardVendor":
                    TxtsVendorCode.Text = FrmView.listvar;
                    TxtsVendorName.Text = FrmView.ListSubVar;
                    TxtsVendorName.ForeColor = Color.Black;
                    break;
                case "GateInwardType":
                    TxtSvendorType.Text = FrmView.listvar;
                    TxtSvendorType.ForeColor = Color.Black;
                    break;

                case "GateInwardItemCode":
                    textBox1.Text = FrmView.listvar;
                    textBox2.Text = FrmView.ListSubVar;
                    TxtItemCode.Text = FrmView.ListSubVar1;
                    TxtItemCode.ForeColor = Color.Black;
                    break;


                case "Department":
                    txtDeptCode.Text = FrmView.listvar;
                    txtDeptName.Text = FrmView.ListSubVar;
                    break;

                case "DCNo":

                    int RowCount1 = GrdScInward.RowCount;
                    String ColorCode = "",GateInwardReworkColorCode = "";
                    if ((GrdScInward.CurrentCell.RowIndex + 1) == RowCount1)
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdScInward, FrmView.listvar, FrmView.ListSubVar1, 1, 3))
                        {
                            RowCount1 = GrdScInward.RowCount;
                            GrdScInward.Rows.Add();
                            GrdScInward.Rows[RowCount1 - 1].Cells[1].Value = FrmView.listvar;
                            GrdScInward.Rows[RowCount1 - 1].Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            GrdScInward.Rows[RowCount1 - 1].Cells[3].Value = FrmView.ListSubVar1;
                            GrdScInward.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar2;
                            GrdScInward.Rows[RowCount1 - 1].Cells[5].Value = FrmView.ListSubVar3;
                            GrdScInward.Rows[RowCount1 - 1].Cells[6].Value = FrmView.ListSubVar4;
                            GrdScInward.Rows[RowCount1 - 1].Cells[9].Value = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            GrdScInward.Rows[RowCount1 - 1].Cells[7].Selected = true;


                            GrdScInward.Rows[RowCount1 - 1].Cells[9].Value = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            //By Teenu
                            // GrdScInward.CurrentRow.Cells[9].Value = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            String FLWeight = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            if (FLWeight == "0.0000" && FLWeight != "")
                            {
                                String Itemcode1 = SW.SWGet_Name("ItemCode", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);

                                int Revno = SW.SWGetMaxCode("Tbl_SubOpMap", "RevNo", "", "SubContractCode", TxtVendorCode.Text, "");
                                String MapWeight = SW.SWGet_NameThree("WeightSQM", "Tbl_SubOpMap", "SubContractCode", TxtVendorCode.Text, "ProductCode" + " + '-' + " + "OperationCode", FrmView.ListSubVar1, "Revno", Convert.ToString(Revno - 1));
                                GrdScInward.Rows[RowCount1 - 1].Cells[8].Value = MapWeight;
                                GrdScInward.Rows[RowCount1 - 1].Cells[11].Value = MapWeight;
                            }
                            else
                            {
                                GrdScInward.Rows[RowCount1 - 1].Cells[8].Value = FLWeight;
                                GrdScInward.Rows[RowCount1 - 1].Cells[11].Value = FLWeight;
                            }


                            //END



                            GrdScInward.CurrentCell = GrdScInward.Rows[RowCount1 - 1].Cells[7];
                            GateInwardReworkColorCode = SW.SWGet_Name("GateInwardReworkColorCode", "Tbl_StoresSettingScreen","1","1");
                            if (GateInwardReworkColorCode == "YES")
                            {
                                ColorCode = SW.SWGet_Name("dctype", "Tbl_scdchd", "DesMemoNo", FrmView.listvar);
                                if (ColorCode == "Subcontractor Item")
                                {
                                    // GrdScInward.Rows[RowCount1 - 1].DefaultCellStyle.BackColor = Color.Yellow;
                                    GrdScInward.Rows[RowCount1 - 1].DefaultCellStyle.BackColor = Color.Yellow;
                                }
                            }
                            if(CmbSubType.Text == "With Process")
                            {
                                String UOM = SW.SWGet_Name("Uom", "Tbl_SCDcDt", "RetItemCode", FrmView.ListSubVar1);
                                GrdScInward.Rows[RowCount1 - 1].Cells[10].Value = UOM;
                            }
                            else if (CmbSubType.Text == "WithOut Process")
                            {
                                String UOM = SW.SWGet_Name("Uom", "Tbl_SCDcIssue", "IssueItemCode", FrmView.ListSubVar1);
                                GrdScInward.Rows[RowCount1 - 1].Cells[10].Value = UOM;
                            }
                          
                            //String Item = SW.SWGet_Name("ItemCode", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            //String UOM = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Item);
                            //if (UOM != "")
                            //{
                            //    GrdScInward.Rows[RowCount1 - 1].Cells[10].Value = UOM;
                            //}
                        }
                        else
                        {
                            MessageBox.Show("SC DC NO /Ret Item Code Already Exists", SW.strCompanyName);
                        }

                    }
                    else
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdScInward, FrmView.listvar, FrmView.ListSubVar1, 1, 3))
                        {
                            GrdScInward.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdScInward.CurrentRow.Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            GrdScInward.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            GrdScInward.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                            GrdScInward.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                            GrdScInward.CurrentRow.Cells[6].Value = FrmView.ListSubVar4;
                            GrdScInward.CurrentRow.Cells[7].Selected = true;
                            GrdScInward.CurrentRow.Cells[9].Value = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            //By Teenu
                            // GrdScInward.CurrentRow.Cells[9].Value = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            String FLWeight = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            if (FLWeight == "0.0000" && FLWeight != "")
                            {
                                String Itemcode1 = SW.SWGet_Name("ItemCode", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);

                                int Revno = SW.SWGetMaxCode("Tbl_SubOpMap", "RevNo", "", "SubContractCode", TxtVendorCode.Text, "");
                                String MapWeight = SW.SWGet_NameThree("WeightSQM", "Tbl_SubOpMap", "SubContractCode", TxtVendorCode.Text, 
                                    "ProductCode" + " + '-' + " + "OperationCode", FrmView.ListSubVar1, "Revno", Convert.ToString(Revno - 1));
                                GrdScInward.CurrentRow.Cells[8].Value = MapWeight;
                                GrdScInward.Rows[RowCount1 - 1].Cells[11].Value = MapWeight;
                            }
                            else
                            {
                                GrdScInward.CurrentRow.Cells[8].Value = FLWeight;
                                GrdScInward.Rows[RowCount1 - 1].Cells[11].Value = FLWeight;
                            }
                            //END
                            GrdScInward.CurrentCell = GrdScInward.CurrentRow.Cells[7];
                            GateInwardReworkColorCode = SW.SWGet_Name("GateInwardReworkColorCode", "Tbl_StoresSettingScreen", "1", "1");
                            if (GateInwardReworkColorCode == "YES")
                            {
                                ColorCode = SW.SWGet_Name("dctype", "Tbl_scdchd", "DesMemoNo", FrmView.listvar);
                                if (ColorCode == "Subcontractor Item")
                                {
                                    GrdScInward.CurrentRow.DefaultCellStyle.BackColor = Color.Yellow;
                                }
                            }
                            //String Item = SW.SWGet_Name("ItemCode", "Tbl_Flowprocessdt", "RetItemCode", FrmView.ListSubVar1);
                            //String UOM = SW.SWGet_Name("UOM", "Tbl_BOMRev", "MaterialCode", FrmView.ListSubVar1);

                            ////  String UOM = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                            //if (UOM != "")
                            //{
                            //    GrdScInward.CurrentRow.Cells[10].Value = UOM;
                            //}
                            if (CmbSubType.Text == "With Process")
                            {
                                String UOM = SW.SWGet_Name("Uom", "Tbl_SCDcDt", "RetItemCode", FrmView.ListSubVar1);
                                GrdScInward.CurrentRow.Cells[10].Value = UOM;
                            }
                            else if (CmbSubType.Text == "WithOut Process")
                            {
                                String UOM = SW.SWGet_Name("Uom", "Tbl_SCDcIssue", "IssueItemCode", FrmView.ListSubVar1);
                                GrdScInward.CurrentRow.Cells[10].Value = UOM;
                            }


                        }
                        else
                        {
                            MessageBox.Show("Sc DC No/Ret Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "ServicePONo":
                    int RowCount3 = GrdSupplier.RowCount;
                    if ((GrdSupplier.CurrentCell.RowIndex + 1) == RowCount3)
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdSupplier, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                        {
                            RowCount3 = GrdSupplier.RowCount;
                            GrdSupplier.Rows.Add();
                            GrdSupplier.Rows[RowCount3 - 1].Cells[0].Value = FrmView.listvar;
                            GrdSupplier.Rows[RowCount3 - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            GrdSupplier.Rows[RowCount3 - 1].Cells[2].Value = FrmView.ListSubVar1;
                            //  GrdSupplier.Rows[RowCount3 - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdSupplier.Rows[RowCount3 - 1].Cells[4].Value = FrmView.ListSubVar2;
                            GrdSupplier.Rows[RowCount3 - 1].Cells[5].Value = FrmView.ListSubVar3;
                            GrdSupplier.Rows[RowCount3 - 1].Cells[8].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                            GrdSupplier.Rows[RowCount3 - 1].Cells[6].Selected = true;
                            GrdSupplier.CurrentCell = GrdSupplier.Rows[RowCount3 - 1].Cells[6];
                        }
                        else
                        {
                            MessageBox.Show("PO No/Item Code Already Exists", SW.strCompanyName);
                        }

                    }
                    else
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdSupplier, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                        {
                            GrdSupplier.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdSupplier.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            GrdSupplier.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            // GrdSupplier.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdSupplier.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                            GrdSupplier.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                            GrdSupplier.Rows[RowCount3 - 1].Cells[8].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);

                            GrdSupplier.CurrentRow.Cells[6].Selected = true;
                            GrdSupplier.CurrentCell = GrdSupplier.CurrentRow.Cells[6];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "PONo":
                    int RowCount = GrdSupplier.RowCount;
                    if ((GrdSupplier.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdSupplier, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                        {
                            RowCount = GrdSupplier.RowCount;
                            GrdSupplier.Rows.Add();
                            GrdSupplier.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdSupplier.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            GrdSupplier.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdSupplier.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdSupplier.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                            GrdSupplier.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar4;
                            GrdSupplier.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar5;
                            GrdSupplier.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_Name("UOM", "Tbl_POSupplierdt", "ItemCode", FrmView.ListSubVar1);
                            GrdSupplier.Rows[RowCount - 1].Cells[6].Selected = true;
                            GrdSupplier.CurrentCell = GrdSupplier.Rows[RowCount - 1].Cells[6];
                        }
                        else
                        {
                            MessageBox.Show("PO No/Item Code Already Exists", SW.strCompanyName);
                        }

                    }
                    else
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdSupplier, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                        {
                            GrdSupplier.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdSupplier.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            GrdSupplier.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdSupplier.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdSupplier.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                            GrdSupplier.CurrentRow.Cells[5].Value = FrmView.ListSubVar4;
                            GrdSupplier.CurrentRow.Cells[7].Value = FrmView.ListSubVar5;
                            GrdSupplier.CurrentRow.Cells[6].Selected = true;
                            GrdSupplier.CurrentCell = GrdSupplier.CurrentRow.Cells[6];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "Item":
                    int RowCountN1 = GrdCust.RowCount;
                    if ((GrdCust.CurrentCell.RowIndex + 1) == RowCountN1)
                    {
                        if (SW.SWGridCheckReapted(GrdCust, FrmView.listvar, 0))
                        {
                            RowCount = GrdCust.RowCount;
                            GrdCust.Rows.Add();
                            GrdCust.Rows[RowCountN1 - 1].Cells[2].Value = FrmView.listvar;
                            GrdCust.Rows[RowCountN1 - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdCust.Rows[RowCountN1 - 1].Cells[4].Value = FrmView.ListSubVar;
                            GrdCust.Rows[RowCountN1 - 1].Cells[5].Value = FrmView.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }

                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdCust, FrmView.listvar, 0))
                        {
                            GrdCust.CurrentRow.Cells[2].Value = FrmView.listvar;
                            GrdCust.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdCust.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                            GrdCust.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;

                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "RetDcItem":
                    //if (CmbRetGrn.Text == "Against GRN")  
                    //{
                    //    int RowCount5 = GrdCust.RowCount;
                    //    if ((GrdCust.CurrentCell.RowIndex + 1) == RowCount5)
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdCust, FrmView.listvar, 0))
                    //        {
                    //            RowCount = GrdCust.RowCount;
                    //            GrdCust.Rows.Add();
                    //            GrdCust.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                    //            GrdCust.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                    //            GrdCust.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                    //            GrdCust.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar3;
                    //            GrdCust.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                    //        }

                    //    }
                    //    else
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdCust, FrmView.listvar, 0))
                    //        {
                    //            GrdCust.CurrentRow.Cells[2].Value = FrmView.listvar;
                    //            GrdCust.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                    //            GrdCust.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                    //            GrdCust.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                    //            GrdCust.CurrentRow.Cells[7].Value = FrmView.ListSubVar2;

                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                    //        }
                    //    }
                    //}
                    //else
                    //{
                    int RowCount5 = GrdCust.RowCount;
                    if ((GrdCust.CurrentCell.RowIndex + 1) == RowCount5)
                    {
                        if (SW.SWGridCheckReaptedThree (GrdCust, FrmView.listvar, FrmView.ListSubVar1,FrmView.ListSubVar5 , 0, 2,8))
                        {
                            RowCount = GrdCust.RowCount;
                            GrdCust.Rows.Add();
                            GrdCust.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdCust.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdCust.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdCust.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar3;
                            GrdCust.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                            GrdCust.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar4;
                         //   GrdCust.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar5;
                            GrdCust.Rows[RowCount - 1].Cells[5].Value = "NOS";
                            GrdCust.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar5;
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }

                    }
                    else
                    {
                        if (SW.SWGridCheckReaptedThree(GrdCust, FrmView.listvar, FrmView.ListSubVar1, FrmView.ListSubVar5, 0, 2,8))
                        {

                            GrdCust.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdCust.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdCust.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdCust.CurrentRow.Cells[3].Value = FrmView.ListSubVar3;
                            GrdCust.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                            GrdCust.CurrentRow.Cells[7].Value = FrmView.ListSubVar4;
                            GrdCust.CurrentRow.Cells[5].Value = "NOS";
                            //GrdCust.CurrentRow.Cells[5].Value = FrmView.ListSubVar5;
                            GrdCust.CurrentRow.Cells[8].Value = FrmView.ListSubVar5;

                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }

                    //}
                    break;


                case "Part":
                    int RowCount4 = GrdCust.RowCount;
                    if ((GrdCust.CurrentCell.RowIndex + 1) == RowCount4)
                    {
                        RowCount = GrdCust.RowCount;
                        GrdCust.Rows.Add();
                        GrdCust.Rows[RowCount4 - 1].Cells[4].Value = FrmView.listvar;
                        GrdCust.Rows[RowCount4 - 1].Cells[5].Selected = true;
                        GrdCust.CurrentCell = GrdCust.Rows[RowCount - 1].Cells[6];
                    }
                    else
                    {
                        GrdCust.CurrentRow.Cells[4].Value = FrmView.listvar;
                        GrdCust.CurrentRow.Cells[5].Selected = true;
                        GrdCust.CurrentCell = GrdSupplier.CurrentRow.Cells[6];
                    }
                    break;

                case "SelectPONo":
                    TxtPoNo.Text = FrmView.listvar;
                    break;
                case "SelectItemCode":
                    textBox3.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCostCategory(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCostCategory(StrFlagtype);
            }
        }

        private void InsertCostCategory(String Type)
        {
            DataTable DtData = new DataTable();
            DataTable DtData6 = new DataTable();
            DataTable DtData5 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate6 = new DataTable();
            DataTable DtAllocate5 = new DataTable();
            DataRow DRow = null;
            DataRow DRow5 = null;
            DataRow DRow6 = null;

            DtData.Columns.Add(new DataColumn("PONo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PODate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoPendingQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("InwardQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("QuantityInNum", typeof(string)));


            DtData6.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SCPO", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SCPODate", typeof(string)));
            DtData6.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData6.Columns.Add(new DataColumn("PndQty", typeof(string)));
            DtData6.Columns.Add(new DataColumn("InwardQty", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Weight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Norms", typeof(string)));
            DtData6.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData6.Columns.Add(new DataColumn("QuantityInNum", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));



            DtData5.Columns.Add(new DataColumn("DcNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("DcDate", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("InwardQty", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData5.Columns.Add(new DataColumn("Jobcardno", typeof(string)));
            //issue fix for not to save duplicate inward number in the database
            if (Type == "Insert")
            {
                CodeGenNew();
            }

            for (int i = 0; i < GrdSupplier.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdSupplier.Rows[i].Cells[6].Value) != "")
                {
                    DRow = DtData.NewRow();
                    DRow["PONo"] = Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value);
                    DRow["PODate"] = Convert.ToString(GrdSupplier.Rows[i].Cells[1].Value);
                    DRow["ItemCode"] = Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value);
                    DRow["PoPendingQty"] = Convert.ToString(GrdSupplier.Rows[i].Cells[5].Value);
                    DRow["InwardQty"] = Convert.ToString(GrdSupplier.Rows[i].Cells[6].Value);
                    DRow["ScheduleNo"] = Convert.ToString(GrdSupplier.Rows[i].Cells[7].Value);
                    DRow["QuantityInNum"] = Convert.ToString(GrdSupplier.Rows[i].Cells[9].Value); 
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            for (int i = 0; i < GrdScInward.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdScInward.Rows[i].Cells[6].Value) != "" )
                {
                    DRow6 = DtData6.NewRow();
                    DRow6["Type"] = Convert.ToString(GrdScInward.Rows[i].Cells[0].Value);
                    DRow6["SCPO"] = Convert.ToString(GrdScInward.Rows[i].Cells[1].Value);
                    DRow6["SCPODate"] = Convert.ToString(GrdScInward.Rows[i].Cells[2].Value);
                    DRow6["RetItemCode"] = Convert.ToString(GrdScInward.Rows[i].Cells[3].Value);
                    DRow6["PndQty"] = Convert.ToString(GrdScInward.Rows[i].Cells[6].Value);
                    DRow6["InwardQty"] = Convert.ToString(GrdScInward.Rows[i].Cells[7].Value);
                    DRow6["Weight"] = Convert.ToString(GrdScInward.Rows[i].Cells[8].Value);
                    DRow6["Norms"] = Convert.ToString(GrdScInward.Rows[i].Cells[9].Value);
                    DRow6["UOM"] = Convert.ToString(GrdScInward.Rows[i].Cells[10].Value);
                    DRow6["QuantityInNum"] = Convert.ToString(GrdScInward.Rows[i].Cells[12].Value);
                    DRow6["SINO"] = Convert.ToInt32(i + 1);
                    DtData6.Rows.Add(DRow6);
                    DtAllocate6 = DtData6;
                }
            }
            for (int i = 0; i < GrdCust.RowCount - 1; i++)
            {

                if (Convert.ToString(GrdCust.Rows[i].Cells[5].Value) != "")
                {
                    DRow5 = DtData5.NewRow();
                    DRow5["DcNo"] = Convert.ToString(GrdCust.Rows[i].Cells[0].Value);
                    DRow5["DcDate"] = Convert.ToString(GrdCust.Rows[i].Cells[1].Value);
                    DRow5["ItemCode"] = Convert.ToString(GrdCust.Rows[i].Cells[2].Value);
                    DRow5["PartCode"] = Convert.ToString(GrdCust.Rows[i].Cells[6].Value);
                    DRow5["InwardQty"] = Convert.ToString(GrdCust.Rows[i].Cells[7].Value);
                    DRow5["Jobcardno"] = Convert.ToString(GrdCust.Rows[i].Cells[8].Value);
                    DRow5["SINO"] = Convert.ToInt32(i + 1);
                    DtData5.Rows.Add(DRow5);
                    DtAllocate5 = DtData5;
                }
            }
            String Vtype = "";
            if (CmbVendorType.Text == "Both")
            {
                Vtype = CmbType.Text;
            }
            else if (CmbVendorType.Text == "Customer")
            {
                Vtype = CmbCustType.Text;
            }
            else if (CmbVendorType.Text == "Returnable GRN")
            {
                Vtype = CmbRetGrn.Text;
            }
            else
            {
                Vtype = "";
            }
            String sChkRecFlag;
            if (ChkReceive.Checked == true)
            {
                sChkRecFlag = "1";
            }
            else
            {
                sChkRecFlag = "0";
            }
            String SchkSubAssemblyS;
            if (ChckSubAss.Checked == true)
            {
                SchkSubAssemblyS = "1";
            }
            else
            {
                SchkSubAssemblyS = "0";
            }
            dt.Rows.Clear();
            dt = BL.GateInward(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text, TxtInwardDate.Text, CmbVendorType.Text, TxtVendorCode.Text,
            TxtVendorName.Text, TxtDcNo.Text, TxtDcDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtLRNo.Text, TxtVehicleNo.Text, txtDeptName.Text, TxtUserName.Text,
            TxtpersonName.Text, TxtAccYear.Text, TxtInwardNo.Text, SWOT_MFG.MdlAuto.StrUserName,
            SW.SWDateNow(), Type, TxtLocationCode.Text, TxtRemarks.Text, DtAllocate, DtAllocate6, DtAllocate5, Vtype,
            TxtPurchaseByCode.Text, CmbSubType.Text, sChkRecFlag, TxtEwabillNo.Text, TxtEbillDate.Text, SchkSubAssemblyS);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("Gate Inward No -- >" + " " + Convert.ToString(TxtInwardNo.Text) + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                string GateInward = TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text;

                DtAllocate.Rows.Clear();
                DtData.Rows.Clear();
                GrdSupplier.Rows.Clear();
                DtAllocate6.Rows.Clear();
                DtData6.Rows.Clear();
                DtAllocate5.Rows.Clear();
                DtData5.Rows.Clear();
                GrdCust.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtDcNo.Text = "";
                TxtBillNo.Text = "";
                TxtVendorCode.Text = "";
                if (GateInward != "")
                {
                    ShowPrintReports(GateInward);
                }

                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Gate Inward");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                LblCusCode.Visible = false;
                LblCusName.Visible = false;
                DataTable DtSelect = new DataTable();
                TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                CodeGen();
                LblType.Visible = false;
                CmbType.Visible = false;
                CmbCustType.Visible = false;
                CmbType.SelectedIndex = -1;
                CmbCustType.SelectedIndex = -1;
                CmbVendorType.SelectedIndex = -1;
                CmbSubType.Enabled = true;
                CmbVendorType.Enabled = true;

                CmbRetGrn.Enabled = true;
                CmbType.Enabled = true;
                CmbCustType.Enabled = true;
                BtnListpo.Visible = false;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        private void Tag()
        {
            if (CmbVendorType.Text == "Supplier")
            {
                GrdSupplier.Tag = "SSSOSONOOO";
                GrdCust.Tag = "OOOOOOOOO";
                GrdScInward.Tag = "OOO OOO OOO OO";
            }
            else if (CmbVendorType.Text == "SubContractor")
            {
                //GrdScInward.Tag = "SSSOSON";
                GrdScInward.Tag = "SSSSOSONOOOOO";
                GrdCust.Tag = "OOOOOOOOO";
                GrdSupplier.Tag = "OOOOOOOO)";
            }
            else if (CmbVendorType.Text == "Both")
            {
                if (CmbType.Text == "Supplier")
                {
                    GrdSupplier.Tag = "SSSOSONOO";
                    GrdCust.Tag = "OOOOOOOOO";
                    GrdScInward.Tag = "OOOOOOOOOO";
                }
                else if (CmbType.Text == "SubContractor")
                {
                    //GrdScInward.Tag = "SSSOSON";
                    //GrdScInward.Tag = "OOOOOOOO";
                    GrdScInward.Tag = "SSSOOSSOOO";
                    //for (int i = 0; i < GrdScInward.RowCount - 1; i++)
                    //{
                    //    if (Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) != "" || Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) == "0" || Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) == null)
                    //    {
                    //        MessageBox.Show("Inward Qty Should Not Be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //        return;
                    //    }
                    //}
                    GrdCust.Tag = "OOOOOOOOO";
                    GrdSupplier.Tag = "OOOOOOOOO";
                }
            }
            else if (CmbVendorType.Text == "Customer")
            {
                GrdScInward.Tag = "OOOOOOOOOO";
                GrdCust.Tag = "OOSOSSONO";
                GrdSupplier.Tag = "OOOOOOOOO";
            }
            //else if (CmbVendorType.Text == "Customer")
            //{
            //    GrdScInward.Tag = "OOOOOOO";
            //    GrdCust.Tag = "SOSSON";
            //    GrdSupplier.Tag = "OOOOOOO";
            //}

            else if (CmbVendorType.Text == "Returnable GRN")
            {
                GrdScInward.Tag = "OOOOOOOOOOO";
                GrdCust.Tag = "SOSOSSONO";
                GrdSupplier.Tag = "OOOOOOOOO";
            }

            else if (CmbVendorType.Text == "Petty Cash")
            {
                GrdScInward.Tag = "OOOOOOOOOOO";
                GrdCust.Tag = "SOSOSSONO";
                GrdSupplier.Tag = "OOOOOOOOO";
            }

        }
        private bool MaxStock()
        {

            bool RetValue = true;
            for (int i = 0; i < GrdSupplier.Rows.Count; i++)
            {
                string ItemCode = Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value);
                string ItemName = Convert.ToString(GrdSupplier.Rows[i].Cells[4].Value);
                string Qty = "";
                DataTable Dt = BL.SupGrnSelect("MaxStock", ItemCode, "", "", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                    Qty = Qty + ItemCode + "--->" + ItemName + "--->" + Dt.Rows[0]["MaxStockQty"].ToString() + Environment.NewLine;
                }
                if (Dt.Rows.Count > 0)
                {
                    MessageBox.Show("This " + Qty + "has reached MaxStock Quantity  Please Contact Purchase Department ", SW.strCompanyName);
                    RetValue = false;
                }

            }


            return RetValue;
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    CodeGenNew();
                }
                String itemdetails = SW.SWGet_Name("GateinwardItemdetails", "Tbl_StoresSettingScreen", "GateinwardItemdetails", "YES");
                Tag();
                for (int i = 0; i < GrdScInward.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) == "" || Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) == "0" || Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) == null)
                    {
                        MessageBox.Show("Inward Qty Should Not Be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                if (SW.ChkReverseData("This InwardNo", "Tbl_SupGrnHd", "SecurityNo", TxtLocationCode.Text + TxtInwardNo.Text + "/" + TxtAccYear.Text, "", "", "Supplier GRN") == false)
                {
                    return;
                }

                if (SW.ChkReverseData("This InwardNo", "Tbl_ScGrnHd", "GateInwardNo", TxtLocationCode.Text + TxtInwardNo.Text + "/" + TxtAccYear.Text, "", "", "Subcontractor GRN") == false)
                {
                    return;
                }
                if (SW.ChkReverseData("This InwardNo", "Tbl_RetGrnHd", "InwardNo", TxtLocationCode.Text + TxtInwardNo.Text + "/" + TxtAccYear.Text, "", "", "Returnnable GRN") == false)
                {
                    return;
                }

                if (itemdetails == "YES")
                {
                    if (CmbVendorType.Text == "Subcontractor")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (SubmitCheckDCPending() == false)
                            {
                                return;
                            }
                        }
                    }
                    else if (CmbVendorType.Text == "Supplier")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (SubmitCheckPoPending() == false)
                            {
                                return;
                            }

                        }
                        //if (MaxStock() == false)
                        //{
                        //    return;
                        //}
                    }
                    else if (CmbVendorType.Text == "Service Po")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (SubmitCheckServicePoPending() == false)
                            {
                                return;
                            }
                        }
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (CmbVendorType.Text != "Petty Cash")
                {
                    if (ChkReceive.Checked == true)
                    {

                        TxtDcNo.Text = "";
                        TxtBillNo.Text = "";
                        TxtDcDate.Text = "";
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        if (TxtDcDate.Text == "" && TxtBillDate.Text == "")
                        {
                            MessageBox.Show("DC Date or Bill Date Should Be Must", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtDcDate.Focus();
                            return;
                        }
                        else if (TxtDcNo.Text == "" && TxtBillNo.Text == "")
                        {
                            MessageBox.Show("DC No Or Bill No Should Be Must", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtDcNo.Focus();
                            return;
                        }
           
                        //else if(Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) != "" && Convert.ToString(GrdScInward.Rows[i].Cells[7].Value) != "0.000")
                        //{
                        //    MessageBox.Show("Inward Qty Should Not Be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        //    return;
                        //}

                    }

                    if (TxtVendorCode.Text == "")
                    {
                        MessageBox.Show("Vendor Code Should Be Must", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtDcNo.Focus();
                        return;
                    }
                }

                else if (CmbVendorType.Text == "Petty Cash")
                {
                    if (TxtPurchaseByName.Text == "")
                    {
                        MessageBox.Show("Purchase By Should Be Must", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtDcDate.Focus();
                        return;
                    }

                }

                if (TxtInwardNo.Text == "")
                {
                    MessageBox.Show("Inward No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtInwardNo.Focus();
                }



                else
                {
                    if (BtnSubmit.Text != "&Submit")
                    {
                        if (itemdetails == "YES")
                        {
                            if (CmbVendorType.Text == "Supplier")
                            {
                                
                                //if (MaxStock() == false)
                                //{
                                //    return;
                                //}
                            }
                            else if (CmbVendorType.Text == "Subcontractor")
                            {
                               // CheckDCPending();
                            }
                        }
                    }
                    if (SW.ValidateForm(this))
                    {
                        if (itemdetails == "YES")
                        {

                            if (SW.SWGridValidate(GrdSupplier))
                            {
                              //  if (SW.SWGridValidate(GrdScInward))
                               // {
                                    if (SW.SWGridValidate(GrdSupplier))
                                    {
                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            ChangeRecord(StrAction);
                                        }
                                    }
                               // }
                            }
                        }
                        else
                        {
                            if (SW.SWGridValidate(GrdSupplier))
                            {

                               // if (SW.SWGridValidate(GrdScInward))
                                //{

                                    if (SW.SWGridValidate(GrdSupplier))
                                    {
                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            ChangeRecord(StrAction);
                                        }
                                    }
                               // }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Gate Inward");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    /// FillGrid();
                    //AutoCostCenterCode();
                    TxtLocationCode.Focus();
                    LblVendorCode.Visible = true;
                    LblVendorName.Visible = true;
                    LblCusCode.Visible = false;
                    LblCusName.Visible = false;
                    TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    GrdSupplier.Rows.Clear();
                    GrdScInward.Rows.Clear();
                    GrdCust.Rows.Clear();
                    LblType.Visible = false;
                    CmbType.Visible = false;
                    CmbCustType.Visible = false;
                    CmbType.SelectedIndex = -1;
                    CmbType.SelectedIndex = -1;
                    CmbSubType.Enabled = false;
                    CmbVendorType.Enabled = false;
                    CmbSubType.Text = "With Process";
                    CmbSubType.Enabled = true;
                    CmbVendorType.Enabled = true;
                    CmbRetGrn.Enabled = true;
                    CmbType.Enabled = true;
                    CmbCustType.Enabled = true;
                    CmbVendorType.SelectedIndex = -1;
                    //CmbVendorType.Text = "Supplier";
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {

                TxtSCostCenterCode.Clear();
                TxtslocationCode.Clear();
                TxtsLocationName.Clear();
                TxtsVendorName.Clear();
                TxtsVendorCode.Clear();
                TxtSvendorType.Clear();
                TxtItemCode.Clear();
                textBox1.Clear();
                textBox2.Clear();
                filter();
                FillGrid1();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGridPo(String InwardNo)
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            GrdSupplier.Rows.Clear();
            DS = BL.SelectGateInward(InwardNo, "SelectSupGate", "", "", "", "", "", "", "");
            //  GrdSupplier.DataSource = DS;
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSupplier.Rows.Add();
                    GrdSupplier.Rows[i].Cells[0].Value = DS.Rows[i]["PoNo"].ToString();
                    GrdSupplier.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GrdSupplier.Rows[i].Cells[2].Value = DS.Rows[i]["ItemCode"].ToString();
                    GrdSupplier.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartno", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                    if (CmbVendorType.Text == "Service Po")
                    {
                        GrdSupplier.Rows[i].Cells[4].Value = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", DS.Rows[i]["ItemCode"].ToString());
                    }
                    else
                    {
                        GrdSupplier.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                    }
                    GrdSupplier.Rows[i].Cells[5].Value = DS.Rows[i]["PoPendingQty"].ToString();
                    GrdSupplier.Rows[i].Cells[6].Value = DS.Rows[i]["InwardQty"].ToString();
                    GrdSupplier.Rows[i].Cells[8].Value = DS.Rows[i]["UOM"].ToString();
                    GrdSupplier.Rows[i].Cells[9].Value = DS.Rows[i]["QtyInNum"].ToString();
                }
                SW.SWRowHeaderNo(GrdSupplier);
            }
        }

        private void FillGridDC(String InwardNo)
        {

            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            GrdScInward.Rows.Clear();
            DS = BL.SelectGateInward(InwardNo, "SelectSCGate", "", "", "", "", "", "", "");
            //  GrdSupplier.DataSource = DS;
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdScInward.Rows.Add();
                    if (CmbSubType.Text == "With Process")
                    {
                        if (DS.Rows[i]["PoType"].ToString() == "Component")
                        {
                            GrdScInward.Rows[i].Cells[0].Value = "Component";
                        }
                        else
                        {
                            GrdScInward.Rows[i].Cells[0].Value = DS.Rows[i]["PoType"].ToString();
                        }
                    }
                    else
                    {
                        if (DS.Rows[i]["PoType"].ToString() == "Component")
                        {
                            GrdScInward.Rows[i].Cells[0].Value = "Component";
                        }
                        else
                        {
                            GrdScInward.Rows[i].Cells[0].Value = DS.Rows[i]["PoType"].ToString();
                        }
                    }
                    GrdScInward.Rows[i].Cells[1].Value = DS.Rows[i]["PoNo"].ToString();
                    GrdScInward.Rows[i].Cells[2].Value = Convert.ToDateTime(DS.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GrdScInward.Rows[i].Cells[3].Value = DS.Rows[i]["ItemCode"].ToString();
                    GrdScInward.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                    GrdScInward.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                    GrdScInward.Rows[i].Cells[6].Value = DS.Rows[i]["PoPendingQty"].ToString();
                    GrdScInward.Rows[i].Cells[7].Value = DS.Rows[i]["InwardQty"].ToString();
                    GrdScInward.Rows[i].Cells[12].Value = DS.Rows[i]["QtyInNum"].ToString();
                   // GrdScInward.Rows[i].Cells[10].Value = DS.Rows[i]["UOM"].ToString();
                }
                SW.SWRowHeaderNo(GrdScInward);
            }
        }
        private void FillGridCust(String InwardNo)
        {

            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            GrdCust.Rows.Clear();
            DS = BL.SelectGateInward(InwardNo, "SelectCustGate", "", "", "", "", "", "", "");
            //  GrdSupplier.DataSource = DS;
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdCust.Rows.Add();
                    if (CmbRetGrn.Text == "Against DC")
                    {
                        GrdCust.Rows[i].Cells[0].Value = DS.Rows[i]["DcNo"].ToString();
                        GrdCust.Rows[i].Cells[1].Value = DS.Rows[i]["DcDate"].ToString();
                        GrdCust.Rows[i].Cells[2].Value = DS.Rows[i]["ItemCode"].ToString();
                        GrdCust.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                        GrdCust.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                        GrdCust.Rows[i].Cells[5].Value = SW.SWGet_Name("UOM", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                        GrdCust.Rows[i].Cells[6].Value = DS.Rows[i]["PartCode"].ToString();
                        GrdCust.Rows[i].Cells[7].Value = DS.Rows[i]["InwardQty"].ToString();
                        GrdCust.Rows[i].Cells[8].Value = DS.Rows[i]["Jobcardno"].ToString();
                    }
                    else
                    {

                        GrdCust.Rows[i].Cells[2].Value = DS.Rows[i]["ItemCode"].ToString();
                        GrdCust.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                        GrdCust.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                        GrdCust.Rows[i].Cells[5].Value = SW.SWGet_Name("UOM", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                        GrdCust.Rows[i].Cells[6].Value = DS.Rows[i]["PartCode"].ToString();
                        GrdCust.Rows[i].Cells[7].Value = DS.Rows[i]["InwardQty"].ToString();
                        GrdCust.Rows[i].Cells[8].Value = DS.Rows[i]["Jobcardno"].ToString();
                    }
                }
                SW.SWRowHeaderNo(GrdCust);
            }
        }
        private void FillGrid()
        {
            try
            {
                DataTable selectDtData = new DataTable();
                selectDtData = BL.SelectGateInward(MdlAuto.StrAccYearNew, "Fill", "", "", "", "", "", "", MdlAuto.StrAccYearNew);

                if (selectDtData.Rows.Count > 0)
                {
                    GrdGateInward.AutoGenerateColumns = false;
                    GrdGateInward.DataSource = selectDtData;
                    SW.SWRowHeaderNo(GrdGateInward);
                }
                else
                {
                    GrdGateInward.AutoGenerateColumns = false;
                    GrdGateInward.DataSource = selectDtData;
                    GrdGateInward.Refresh();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            //if (selectDtData.Rows.Count > 0)
            //{
            //    for (int i = 0; i < selectDtData.Rows.Count; i++)
            //    {
            //        GrdGateInward.Rows.Add();
            //        GrdGateInward.Rows[i].Cells[0].Value = selectDtData.Rows[i]["InwardNo"].ToString();
            //        GrdGateInward.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["InwardDate"]).ToString("dd/MM/yyyy");
            //        GrdGateInward.Rows[i].Cells[2].Value = selectDtData.Rows[i]["VendorType"].ToString();
            //        GrdGateInward.Rows[i].Cells[3].Value = selectDtData.Rows[i]["VendorName"].ToString();
            //    }
            //}      
        }

        private void TxtCostCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostCenter");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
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

        private void TxtCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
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


        private void TxtCostCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostCenter");
                        FrmV.ShowDialog(this);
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

        private void TxtCostCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.ShowDialog(this);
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

        private void TxtCostCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtLocationCode, LblF1, 0);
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

        private void TxtSCostCenterCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateInward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtSCostCenterCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCostCenterCode.Text == "Press F1 For Choose")
            {
                TxtSCostCenterCode.Text = "";
                TxtSCostCenterCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtSCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtSCostCenterCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCostCenterCode.Text.Length == 0)
            {
                TxtSCostCenterCode.Text = "Press F1 For Choose";
                TxtSCostCenterCode.ForeColor = Color.Gray;

            }
        }

        private void TxtSCostCenterCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
                        e.Handled = true;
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



        private void FrmCostCenter_FormClosing(object sender, FormClosingEventArgs e)
        {

        }

        private void FrmCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void FrmCostCenter_Load(object sender, EventArgs e)
        {

        }

        public void DisplayTable(String InwardNo, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectGateInward(InwardNo, "Select", "", "", "", "", "", "", "");
                if (DT.Rows.Count > 0)
                {

                    string[] no = InwardNo.Split('/');

                    TxtInwardNo.Text = no[0].Substring(no[0].Length - 5, 5);

                    if (Convert.ToString(DT.Rows[0]["InwardDate"]) == "")
                    {
                        TxtInwardDate.Text = "";
                    }
                    else
                    {
                        TxtInwardDate.Text = Convert.ToDateTime(DT.Rows[0]["InwardDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                    CmbVendorType.Text = DT.Rows[0]["VendorType"].ToString();
                    TxtVendorCode.Text = DT.Rows[0]["VendorCode"].ToString();
                    TxtVendorName.Text = DT.Rows[0]["VendorName"].ToString();

                    TxtDcNo.Text = DT.Rows[0]["DCNo"].ToString();
                    if (Convert.ToString(DT.Rows[0]["DCDate"]) == "")
                    {
                        TxtDcDate.Text = "";
                    }
                    else
                    {
                        TxtDcDate.Text = Convert.ToDateTime(DT.Rows[0]["DCDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtBillNo.Text = DT.Rows[0]["BillNo"].ToString();
                    TxtBillDate.Text = DT.Rows[0]["BillDate"].ToString();
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    TxtLRNo.Text = DT.Rows[0]["LRNo"].ToString();
                    TxtVehicleNo.Text = DT.Rows[0]["VehicleNo"].ToString();
                    txtDeptName.Text = DT.Rows[0]["Department"].ToString();
                    txtDeptCode.Text = SW.SWGetTblFld("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentCode", txtDeptName.Text, "", "", "", "");

                    TxtpersonName.Text = DT.Rows[0]["PersonName"].ToString();
                    TxtUserName.Text = DT.Rows[0]["UserName"].ToString();
                    TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    if (Convert.ToString(DT.Rows[0]["BillDate"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = Convert.ToDateTime(DT.Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                    }
                    string Time = Convert.ToDateTime(DT.Rows[0]["EntryDate"].ToString()).ToString("hh:mm tt");
                    if (Time == "12:00 AM")
                    {
                        TxtGRNTime.Text = "";
                    }
                    else
                    {
                        TxtGRNTime.Text = Time;
                    }
                    if (CmbVendorType.Text == "Both")
                    {
                        CmbType.Text = DT.Rows[0]["VType"].ToString();
                        if (CmbType.Text == "SubContractor")
                        {
                            CmbSubType.Text = DT.Rows[0]["SubType"].ToString();
                        }
                    }
                    else if (CmbVendorType.Text == "Customer")
                    {
                        CmbCustType.Text = DT.Rows[0]["VType"].ToString();
                    }
                    else if (CmbVendorType.Text == "Returnable GRN")
                    {
                        CmbRetGrn.Text = DT.Rows[0]["VType"].ToString();
                    }
                    else if (CmbVendorType.Text == "SubContractor")
                    {
                        CmbSubType.Text = DT.Rows[0]["SubType"].ToString();
                    }
                    if (Convert.ToString(DT.Rows[0]["ChkReceive"]).ToString() == "1")
                    {
                        ChkReceive.Checked = true;
                    }
                    else
                    {
                        ChkReceive.Checked = false;
                    }
                    TxtPurchaseByCode.Text = DT.Rows[0]["PurchaseBy"].ToString();
                    TxtPurchaseByName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DT.Rows[0]["PurchaseBy"].ToString());
                    TxtVendorCode.Text = DT.Rows[0]["VendorCode"].ToString();
                    TxtVendorName.Text = DT.Rows[0]["VendorName"].ToString();
                    TxtEwabillNo.Text = DT.Rows[0]["EwayBillNo"].ToString();
                    if (Convert.ToString(DT.Rows[0]["EwayBillDate"]) == "")
                    {
                        TxtEbillDate.Text = "";
                    }
                    else
                    {
                        TxtEbillDate.Text = Convert.ToDateTime(DT.Rows[0]["EwayBillDate"]).ToString("dd/MM/yyyy");
                    }
                    //DtpEway.Text = DT.Rows[0]["EwayBillDate"].ToString();
                    CmbSubType.Enabled = false;
                    CmbVendorType.Enabled = false;
                    CmbRetGrn.Enabled = false;
                    CmbType.Enabled = false;
                    CmbCustType.Enabled = false;
                    TxtVendorCode.Enabled = false;

                    // newly added HEMADEVI A(26-06-2019)--kusakabe
                    if (Convert.ToString(DT.Rows[0]["SchkSubAssemblyS"]).ToString() == "1")
                    {
                        ChckSubAss.Checked = true;
                    }
                    else
                    {
                        ChckSubAss.Checked = false;
                    }

                }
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
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_GateInward", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtInwardNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtInwardDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtInwardDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }


                    //if (CmbVendorType.Text == "")
                    //{
                    //    CmbVendorType.Text = "Supplier";
                    //}


                    CmbVendorType.Focus();
                }
            }
        }


        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_GateInward", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtInwardNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));

                }
            }
        }


        private void GrdCostCenter_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGateInward);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCenter_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGateInward);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }


        private void txtStateName_KeyDown(object sender, KeyEventArgs e)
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

        private void txtStateName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtInwardDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                DTP1.Refresh();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void DTP4_ValueChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        TxtDcDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        //        if (TxtDcDate.Text != "" && TxtInwardDate.Text != "")
        //        {
        //            if (SW.EntryDtChkGrt("DC  Date", Convert.ToDateTime(TxtInwardDate.Text), Convert.ToDateTime(TxtDcDate.Text), "Inward Date") == false)
        //            {
        //                TxtDcDate.Text = "";
        //                TxtDcDate.Focus();
        //            }
        //        }
        //        DTP4.Refresh();
        //    }



        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void DTP5_ValueChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        TxtBillDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        //        if (TxtBillDate.Text != "" && TxtInwardDate.Text != "")
        //        {
        //            if (SW.EntryDtChkGrt("Bill  Date", Convert.ToDateTime(TxtInwardDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Inward Date") == false)
        //            {
        //                TxtBillDate.Text = "";
        //                TxtBillDate.Focus();
        //            }

        //        }
        //        DTP5.Refresh();
        //    }



        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    LblF1.Visible = true;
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
                    LblF1.Visible = false;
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                            FrmV.ShowDialog(this);
                            CodeGen();
                        }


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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (CmbVendorType.Text != "")
                //{
                Callsearch("Vender");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
                //}
                //else
                //{
                //    MessageBox.Show("Please select the Vendor Type", SW.strCompanyName);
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

        private void TxtVendorCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_Layout(object sender, LayoutEventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        //if (CmbVendorType.Text != "")
                        //{
                        Callsearch("Vender");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.ShowDialog(this);
                        ////}
                        ////else
                        ////{
                        ////    MessageBox.Show("Please select the Vendor Type", SW.strCompanyName);
                        ////}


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

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (CmbVendorType.Text != "")
                    //{
                    Callsearch("Vender");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please select the Vendor Type", SW.strCompanyName);
                    //}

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

        private void DisplaySupDt(String InwardNo)
        {
            FillGridPo(InwardNo);
        }
        private void DisplayScDt(String InwardNo)
        {
            FillGridDC(InwardNo);
        }

        private void DisplayCustDt(String InwardNo)
        {
            FillGridCust(InwardNo);
        }
        private void GrdGateInward_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value) != "")
                {
                    if (GrdGateInward.CurrentCell.ColumnIndex == 6)
                    {



                        SW.SetFunctionalrights("Stores", "Gate Inward");
                        StrAction = "Update";
                        TxtInwardNo.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value);
                        TxtInwardDate.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardDate"].Value);

                        DisplayTable(Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value), "Select");
                        DisplaySupDt(Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value));
                        DisplayScDt(Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value));
                        DisplayCustDt(Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value));
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        txtDeptCode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", txtDeptName.Text);
                        TxtInwardNo.Focus();
                        TblGateInward.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");


                    }
                    else if (GrdGateInward.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Stores", "Gate Inward");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This InwardNo", "Tbl_SupGrnHd", "SecurityNo", Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value), "", "", "Supplier GRN"))
                        {

                            if (SW.ChkReverseData("This InwardNo", "Tbl_ScGrnHd", "GateInwardNo", Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value), "", "", "Subcontractor GRN"))
                            {

                                if (SW.ChkReverseData("This InwardNo", "Tbl_RetGrnHd", "InwardNo", Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value), "", "", "Returnnable GRN"))
                                {


                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {


                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SelectGateInward(Convert.ToString(GrdGateInward.CurrentRow.Cells["InwardNo"].Value), "Delete", "", "", MdlAuto.StrUserName, "", "", "", "");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("Deleted Successfully", SW.strCompanyName);

                                            DataTable DtSelect = new DataTable();


                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                        SW.SWCntrlsClear(this);
                                        SW.SWFormButtonStatus(this, "Save");
                                        //AutoCostCenterCode();
                                        SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                                        filter();
                                        FillGrid();
                                        TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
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

        private void TblGateInward_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblGateInward.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";

                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                    filter();
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtInwardDate.ReadOnly = true;
                }
                else
                {

                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        GrdCust.Rows.Clear();
                        GrdScInward.Rows.Clear();
                        GrdSupplier.Rows.Clear();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CmbVendorType.Enabled = true;
                        CmbSubType.Enabled = true;
                        CmbRetGrn.Enabled = true;
                        CmbType.Enabled = true;
                        CmbCustType.Enabled = true;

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

        private void TxtSCostCenterCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateInward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtSCostCenterCode_Enter_1(object sender, EventArgs e)
        {

        }

        private void TxtSCostCenterCode_Leave_1(object sender, EventArgs e)
        {

        }

        private void TxtSCostCenterCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtSCostCenterCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtSCostCenterCode_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void FrmGateInward_Activated(object sender, EventArgs e)
        {
            try
            {

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

                //String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cost Center", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp == "")
                //{
                //    MdlAuto.StrUpate = "0";
                //}
                //else
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cost Center", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp1 == "")
                //{
                //    MdlAuto.StrDelete = "0";
                //}
                //else
                //{
                //    MdlAuto.StrDelete = "1";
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

        private void FrmGateInward_FormClosing(object sender, FormClosingEventArgs e)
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

                ///   Environment.Exit(0);
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Gate Inward");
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

        private void FrmGateInward_KeyPress(object sender, KeyPressEventArgs e)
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
        private void HighlightItemCode(string itemCode)
        {
            int colIndex = 3; // Item Code column index (confirm)

            // Clear previous highlight
            for (int i = GrdPoItem.Rows.Fixed; i < GrdPoItem.Rows.Count; i++)
            {
                GrdPoItem.Rows[i].Style = null;   // restores original green style
            }

            // Apply red style to full row
            for (int i = GrdPoItem.Rows.Fixed; i < GrdPoItem.Rows.Count; i++)
            {
                if (GrdPoItem[i, colIndex] != null &&
                    GrdPoItem[i, colIndex].ToString() == itemCode)
                {
                    GrdPoItem.Rows[i].Style = GrdPoItem.Styles["RowRed"];
                    GrdPoItem.TopRow = i;  // auto scroll
                    break;
                }
            }
        }





        private void FrmGateInward_Load(object sender, EventArgs e)
        {
            try
            {
                if (GrdPoItem.Styles["RowRed"] == null)
                {
                    CellStyle redStyle = GrdPoItem.Styles.Add("RowRed");
                    redStyle.BackColor = Color.Red;
                    redStyle.ForeColor = Color.Red;
                }
                SW.SWFormColor(this);
                SW.SWGridColor(GrdGateInward);
                SW.SWRowHeaderNo(GrdGateInward);
                SW.SWGridColor(GrdSupplier);
                SW.SWRowHeaderNo(GrdSupplier);
                //SW.SWGridColor(GrdScInward);
                SW.SWRowHeaderNo(GrdScInward);
                SW.SWGridColor(GrdCust);
                SW.SWRowHeaderNo(GrdCust);
                SW.SetFunctionalrights("Stores", "Gate Inward");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //   FillGrid();
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                LblCusCode.Visible = false;
                LblCusName.Visible = false;
                TxtLocationCode.Focus();
                //CmbVendorType.Text = "Supplier";
                TxtDcDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtBillDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                DTP1.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                DataTable DtSelect = new DataTable();
                CodeGen();
                CmbSubType.Text = "With Process";
                CmbSubType.Enabled = true;
                CmbVendorType.Enabled = true;

                CmbRetGrn.Enabled = true;
                CmbType.Enabled = true;
                CmbCustType.Enabled = true;
                String itemdetails = SW.SWGet_Name("GateinwardItemdetails", "Tbl_StoresSettingScreen", "GateinwardItemdetails", "NO");
                if (itemdetails == "NO")
                {
                    GrpCustomer.Visible = false;
                    GrpSc.Visible = false;
                    GrpSup.Visible = false;
                }
                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {
                    ChckSubAss.Visible = true;
                }
                else
                {
                    ChckSubAss.Visible = false;
                }

                //DTP5.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
               // DTP5.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("DC  Date", Convert.ToDateTime(TxtInwardDate.Text), Convert.ToDateTime(TxtDcDate.Text), "Grn Date") == false)
                    {
                        TxtDcDate.Text = "";
                        TxtDcDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDcDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill  Date", Convert.ToDateTime(TxtInwardDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Grn Date") == false)
                    {
                        TxtBillDate.Text = "";
                        TxtBillDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }





        }

        private void CmbVendorType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInwardDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;

                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii,TxtInwardDate);
                //    }
                //    else
                //    {
                //        e.Handled = true;
                //    }
                //}
                //else
                //{
                //    e.Handled = false;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGateInward_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGateInward);
        }

        private void TxtDcNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtDcNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("DCNo", "Tbl_GateInward", "VendorCode", TxtVendorCode.Text, "AccYear", TxtAccYear.Text, "DCNo", TxtDcNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This  DC No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtDcNo.Clear();
                                TxtDcNo.Focus();
                            }
                        }
                    }

                }
                else
                {

                    if (TxtDcNo.Text != "")
                    {
                        int Tmpvar2 = 0;
                        Tmpvar2 = SW.ChkRecordsThree("Tbl_GateInward", "VendorCode", TxtVendorCode.Text, "AccYear", TxtAccYear.Text, "DcNo", TxtDcNo.Text);
                        if (Tmpvar2 > 1)
                        {
                            if (MessageBox.Show("This  DC No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtDcNo.Clear();
                                TxtDcNo.Focus();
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

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void txtDeptName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void txtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void txtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void txtDeptName_Enter(object sender, EventArgs e)
        {
            try
            {
                lblDept.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDeptName_Leave(object sender, EventArgs e)
        {
            try
            {
                lblDept.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDcNo_Leave(object sender, EventArgs e)
        {
            if (TxtDcNo.Text != "")
            {
                TxtDcDate.Focus();
            }
        }

        private void TxtBillNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtBillNo_Leave(object sender, EventArgs e)
        {
            if (TxtBillNo.Text != "")
            {
                TxtBillDate.Focus();
            }
        }

        private void TxtBillNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtBillNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("BillNo", "Tbl_GateInward", "VendorCode", TxtVendorCode.Text, "AccYear", TxtAccYear.Text, "BillNo", TxtBillNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This  Bill No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtBillNo.Clear();
                                TxtBillNo.Focus();
                            }
                        }
                    }
                }

                else
                {

                    if (TxtBillNo.Text != "")
                    {
                        int Tmpvar2 = 0;
                        Tmpvar2 = SW.ChkRecordsThree("Tbl_GateInward", "VendorCode", TxtVendorCode.Text, "AccYear", TxtAccYear.Text, "BillNo", TxtBillNo.Text);
                        if (Tmpvar2 > 1)
                        {
                            if (MessageBox.Show("This  Bill No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtBillNo.Clear();
                                TxtBillNo.Focus();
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

        private void CmbVendorType_SelectedIndexChanged(object sender, EventArgs e)
        {
            BtnListpo.Visible = false;
            if (CmbVendorType.Text == "Customer")
            {
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                LblVendorCode.Visible = false;
                LblVendorName.Visible = false;
                LblCusCode.Visible = true;
                LblCusName.Visible = true;
                GrpCustomer.Visible = true;
                GrpSc.Visible = false;
                GrpSup.Visible = false;
                CmbCustType.Visible = true;
                CmbCustType.SelectedIndex = 0;
                CmbType.SelectedIndex = -1;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                LblType.Visible = true;
                CmbType.Visible = false;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                GrdCust.Columns[4].Visible = true;
                GrdCust.Columns[0].Visible = false;
                GrdCust.Columns[1].Visible = false;
                //GrdCust.Columns[6].Visible = false;
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
             //   DTP4.Enabled = true;
              //  DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = true;

            }

            else if (CmbVendorType.Text == "Sales Return")
            {
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                LblVendorCode.Visible = false;
                LblVendorName.Visible = false;
                LblCusCode.Visible = true;
                LblCusName.Visible = true;
                GrpCustomer.Visible = true;
                GrpSc.Visible = false;
                GrpSup.Visible = false;
                CmbCustType.Visible = false;
                CmbType.SelectedIndex = -1;
                CmbCustType.SelectedIndex = -1;
                LblType.Visible = false;
                CmbType.Visible = false;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                GrdCust.Columns[4].Visible = true;
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
               // DTP4.Enabled = true;
                //DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = false;
            }
            else if (CmbVendorType.Text == "Supplier")
            {
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                CmbType.SelectedIndex = -1;
                CmbCustType.SelectedIndex = -1;
                GrpSc.Visible = false;
                GrpSup.Visible = true;
                GrpCustomer.Visible = false;
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                LblCusCode.Visible = false;
                LblCusName.Visible = false;
                LblType.Visible = false;
                CmbType.Visible = false;
                CmbCustType.Visible = false;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                GrdSupplier.Columns[3].Visible = true;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
              //  DTP4.Enabled = true;
             //   DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = false;
                BtnListpo.Visible = true;
            }
            else if (CmbVendorType.Text == "Service Po")
            {
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                CmbType.SelectedIndex = -1;
                CmbCustType.SelectedIndex = -1;
                GrpSc.Visible = false;
                GrpSup.Visible = true;
                GrpCustomer.Visible = false;
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                LblCusCode.Visible = false;
                LblCusName.Visible = false;
                LblType.Visible = false;
                CmbType.Visible = false;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                GrdSupplier.Columns[3].Visible = false;
                CmbCustType.Visible = false;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
              //  DTP4.Enabled = true;
              //  DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = false;
            }
            else if (CmbVendorType.Text == "SubContractor")
            {
                CmbSubType.Text = "With Process";
                CmbSubType.Enabled = true;
                CmbVendorType.Enabled = true;
                CmbSubType.Visible = true;
                lblSubType.Visible = true;
                CmbType.SelectedIndex = -1;
                CmbCustType.SelectedIndex = -1;
                LblType.Visible = false;
                CmbType.Visible = false;
                GrpSc.Visible = true;
                GrpSup.Visible = false;
                GrpCustomer.Visible = false;
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                LblCusCode.Visible = false;
                LblCusName.Visible = false;
                CmbCustType.Visible = false;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
             //   DTP4.Enabled = true;
             //   DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = false;
            }
            else if (CmbVendorType.Text == "Both")
            {
                CmbSubType.Text = "With Process";
                CmbSubType.Enabled = true;
                CmbVendorType.Enabled = true;
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                GrpSc.Visible = false;
                GrpSup.Visible = true;
                GrpCustomer.Visible = false;
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                LblCusCode.Visible = false;
                LblCusName.Visible = false;
                LblType.Visible = true;
                CmbType.Visible = true;
                CmbType.SelectedIndex = 0;
                CmbCustType.SelectedIndex = -1;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                CmbCustType.Visible = false;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
              //  DTP4.Enabled = true;
               // DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = false;
                BtnListpo.Visible = true;
            }
            else if (CmbVendorType.Text == "Returnable GRN")
            {
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                //   LblCusCode.Visible = true;
                //  LblCusName.Visible = true;
                GrpCustomer.Visible = true;
                GrpSc.Visible = false;
                GrpSup.Visible = false;
                CmbCustType.Visible = false;
                CmbCustType.SelectedIndex = 0;
                CmbType.SelectedIndex = -1;
                CmbRetGrn.Visible = true;
                CmbRetGrn.SelectedIndex = 0;
                LblType.Visible = true;
                CmbType.Visible = false;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                GrdCust.Columns[0].Visible = true;
                GrdCust.Columns[1].Visible = true;
                GrdCust.Columns[6].Visible = true;
                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = false;
                TxtVendorCode.BackColor = Color.White;
                TxtVendorName.BackColor = Color.LightGray;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
              //  DTP4.Enabled = true;
              //  DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.White;
                TxtDcNo.BackColor = Color.White;
                TxtBillDate.BackColor = Color.White;
                TxtBillNo.BackColor = Color.White;
                TxtPurchaseByCode.Visible = false;
                TxtPurchaseByName.Visible = false;
                LblPurchaseBy.Visible = false;
                ChkReceive.Visible = false;

            }
            else if (CmbVendorType.Text == "Petty Cash")
            {
                CmbSubType.Visible = false;
                lblSubType.Visible = false;
                LblVendorCode.Visible = true;
                LblVendorName.Visible = true;
                //   LblCusCode.Visible = true;
                //  LblCusName.Visible = true;
                GrpCustomer.Visible = true;
                GrpSc.Visible = false;
                GrpSup.Visible = false;
                CmbRetGrn.Visible = false;
                CmbRetGrn.SelectedIndex = -1;
                CmbCustType.Visible = false;
                CmbCustType.SelectedIndex = 0;
                CmbType.SelectedIndex = -1;
                LblType.Visible = false;
                CmbType.Visible = false;
                GrdCust.Rows.Clear();
                GrdSupplier.Rows.Clear();
                GrdScInward.Rows.Clear();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
                GrdCust.Columns[0].Visible = false;
                GrdCust.Columns[1].Visible = false;
                GrdCust.Columns[6].Visible = false;

                TxtVendorCode.Enabled = true;
                TxtVendorName.Enabled = true;
                TxtVendorCode.BackColor = Color.LightGray;
                TxtVendorName.BackColor = Color.White;
                TxtDcDate.Enabled = true;
                TxtDcNo.Enabled = true;
                TxtBillDate.Enabled = true;
                TxtBillNo.Enabled = true;
               // DTP4.Enabled = true;
               // DTP5.Enabled = true;
                TxtDcDate.BackColor = Color.LightGray;
                TxtDcNo.BackColor = Color.LightGray;
                TxtBillDate.BackColor = Color.LightGray;
                TxtBillNo.BackColor = Color.LightGray;
                TxtPurchaseByCode.Visible = true;
                TxtPurchaseByName.Visible = true;
                LblPurchaseBy.Visible = true;
                ChkReceive.Visible = false;

            }

            txtDeptCode.Text = "";
            txtDeptName.Text = "";
            TxtVendorCode.Text = "";
            TxtVendorName.Text = "";
            TxtBillNo.Text = "";
            TxtBillDate.Text = "";
            TxtDcNo.Text = "";
            TxtDcDate.Text = "";
            TxtVehicleNo.Text = "";
            String itemdetails = SW.SWGet_Name("GateinwardItemdetails", "Tbl_StoresSettingScreen", "GateinwardItemdetails", "NO");
            if (itemdetails == "NO")
            {
                GrpCustomer.Visible = false;
                GrpSc.Visible = false;
                GrpSup.Visible = false;
            }
        }
        private void filter()
        {
            TxtsLocationName.ForeColor = Color.Gray;
            TxtsLocationName.Text = "Press F1 For Choose";
            this.TxtsLocationName.Leave += new System.EventHandler(this.TxtsLocationName_Leave);
            this.TxtsLocationName.Enter += new System.EventHandler(this.TxtsLocationName_Enter);
            TxtSCostCenterCode.ForeColor = Color.Gray;
            TxtSCostCenterCode.Text = "Press F1 For Choose";
            this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
            this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
            TxtsVendorName.ForeColor = Color.Gray;
            TxtsVendorName.Text = "Press F1 For Choose";
            this.TxtsVendorName.Leave += new System.EventHandler(this.TxtsVendorName_Leave);
            this.TxtsVendorName.Enter += new System.EventHandler(this.TxtsVendorName_Enter);
            TxtSvendorType.ForeColor = Color.Gray;
            TxtSvendorType.Text = "Press F1 For Choose";
            this.TxtSvendorType.Leave += new System.EventHandler(this.TxtSvendorType_Leave);
            this.TxtSvendorType.Enter += new System.EventHandler(this.TxtSvendorType_Enter);
            TxtItemCode.ForeColor = Color.Gray;
            TxtItemCode.Text = "Press F1 For Choose";
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
        }

        private void TxtsLocationName_Enter(object sender, EventArgs e)
        {
            if (TxtsLocationName.Text == "Press F1 For Choose")
            {
                TxtsLocationName.Text = "";
                TxtsLocationName.ForeColor = Color.Gray;
            }
        }

        private void TxtsLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateInwardLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtsLocationName_Leave(object sender, EventArgs e)
        {
            if (TxtsLocationName.Text.Length == 0)
            {
                TxtsLocationName.Text = "Press F1 For Choose";
                TxtsLocationName.ForeColor = Color.Gray;

            }
        }

        private void TxtsLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInwardLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtsLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInwardLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtsVendorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateInwardVendor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtsVendorName_Enter(object sender, EventArgs e)
        {
            if (TxtsVendorName.Text == "Press F1 For Choose")
            {
                TxtsVendorName.Text = "";
                TxtsVendorName.ForeColor = Color.Gray;
            }
        }

        private void TxtsVendorName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInwardVendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtsVendorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInwardVendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtsVendorName_Leave(object sender, EventArgs e)
        {
            if (TxtsVendorName.Text.Length == 0)
            {
                TxtsVendorName.Text = "Press F1 For Choose";
                TxtsVendorName.ForeColor = Color.Gray;

            }
        }

        private void TxtSvendorType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateInwardType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtSvendorType_Enter(object sender, EventArgs e)
        {
            if (TxtSvendorType.Text == "Press F1 For Choose")
            {
                TxtSvendorType.Text = "";
                TxtSvendorType.ForeColor = Color.Gray;
            }
        }

        private void TxtSvendorType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInwardType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtSvendorType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInwardType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtSvendorType_Leave(object sender, EventArgs e)
        {
            if (TxtSvendorType.Text.Length == 0)
            {
                TxtSvendorType.Text = "Press F1 For Choose";
                TxtSvendorType.ForeColor = Color.Gray;

            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP3.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
                }
                DTP3.Refresh();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (Dtp6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
                }
                Dtp6.Refresh();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length <= 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtFrom.Clear();
                        }
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {

            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void Emt()
        {
            if (TxtSCostCenterCode.Text == "Press F1 For Choose")
            {
                TxtSCostCenterCode.Text = "";
            }
            if (TxtSvendorType.Text == "Press F1 For Choose")
            {
                TxtSvendorType.Text = "";
            }
            if (TxtsVendorName.Text == "Press F1 For Choose")
            {
                TxtsVendorName.Text = "";
            }
            if (TxtsLocationName.Text == "Press F1 For Choose")
            {
                TxtsLocationName.Text = "";
            }
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSCostCenterCode.Text == "")
            {
                TxtSCostCenterCode.ForeColor = Color.Gray;
                TxtSCostCenterCode.Text = "Press F1 For Choose";
                this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
                this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
            }
            if (TxtSvendorType.Text == "")
            {
                TxtSvendorType.ForeColor = Color.Gray;
                TxtSvendorType.Text = "Press F1 For Choose";
                this.TxtSvendorType.Leave += new System.EventHandler(this.TxtSvendorType_Leave);
                this.TxtSvendorType.Enter += new System.EventHandler(this.TxtSvendorType_Enter);
            }
            if (TxtsLocationName.Text == "")
            {
                TxtsLocationName.ForeColor = Color.Gray;
                TxtsLocationName.Text = "Press F1 For Choose";
                this.TxtsLocationName.Leave += new System.EventHandler(this.TxtsLocationName_Leave);
                this.TxtsLocationName.Enter += new System.EventHandler(this.TxtsLocationName_Enter);
            }
            if (TxtsVendorName.Text == "")
            {
                TxtsVendorName.ForeColor = Color.Gray;
                TxtsVendorName.Text = "Press F1 For Choose";
                this.TxtsVendorName.Leave += new System.EventHandler(this.TxtsVendorName_Leave);
                this.TxtsVendorName.Enter += new System.EventHandler(this.TxtsVendorName_Enter);
            }
            if (TxtItemCode.Text == "")
            {
                TxtItemCode.ForeColor = Color.Gray;
                TxtItemCode.Text = "Press F1 For Choose";
                this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
                this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            }

        }
        private void FillGrid1()
        {
            try
            {
                DataTable selectDtData = new DataTable();
                selectDtData = BL.SelectGateInward("", "ShowAll", "", "", "", "", "", "", MdlAuto.StrAccYearNew);
                if (selectDtData.Rows.Count > 0)
                {
                    GrdGateInward.AutoGenerateColumns = false;
                    GrdGateInward.DataSource = selectDtData;
                    SW.SWRowHeaderNo(GrdGateInward);
                }
                else
                {
                    GrdGateInward.AutoGenerateColumns = false;
                    GrdGateInward.DataSource = selectDtData;
                    GrdGateInward.Refresh();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            //if (selectDtData.Rows.Count > 0)
            //{
            //    for (int i = 0; i < selectDtData.Rows.Count; i++)
            //    {
            //        GrdGateInward.Rows.Add();
            //        GrdGateInward.Rows[i].Cells[0].Value = selectDtData.Rows[i]["InwardNo"].ToString();
            //        GrdGateInward.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["InwardDate"]).ToString("dd/MM/yyyy");
            //        GrdGateInward.Rows[i].Cells[2].Value = selectDtData.Rows[i]["VendorType"].ToString();
            //        GrdGateInward.Rows[i].Cells[3].Value = selectDtData.Rows[i]["VendorName"].ToString();
            //    }
            //}
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emt();
            try
            {


                DataTable DT = new DataTable();
                DT = BL.SelectGateInward(TxtSCostCenterCode.Text, "Process", TxtsVendorCode.Text, TxtSvendorType.Text, TxtslocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear);
                GrdGateInward.DataSource = DT;
                //int row = DT.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i < row; i++)
                //    {
                //        GrdGateInward.Rows.Add();
                //        GrdGateInward.Rows[i].Cells[0].Value = DT.Rows[i]["InwardNo"].ToString();
                //        GrdGateInward.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InwardDate"]).ToString("dd/MM/yyyy");
                //        GrdGateInward.Rows[i].Cells[2].Value = DT.Rows[i]["VendorType"].ToString();
                //        GrdGateInward.Rows[i].Cells[3].Value = DT.Rows[i]["VendorName"].ToString();

                //    }
                //}

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

            sShow();
        }

        private void TxtVendorCode_TextChanged(object sender, EventArgs e)
        {
            //  FillGridPo();
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdSupplier_DoubleClick(object sender, EventArgs e)
        {

            if (GrdSupplier.CurrentCell.ColumnIndex == 0)
            {
                if (CmbVendorType.Text == "Supplier" || CmbVendorType.Text == "Both")
                {
                    Callsearch("PONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }
                else if (CmbVendorType.Text == "Service Po")
                {
                    Callsearch("ServicePONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }
            }
        }

        private void GrdSupplier_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {

                if (GrdSupplier.CurrentCell.ColumnIndex == 0)
                {
                    if (CmbVendorType.Text == "Supplier" || CmbVendorType.Text == "Both")
                    {
                        Callsearch("PONo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.Show(this);
                    }
                    else if (CmbVendorType.Text == "Service Po")
                    {
                        Callsearch("ServicePONo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.Show(this);
                    }
                }

            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdSupplier, 0, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdSupplier.RowCount > 1)
                {
                    SW.STRowDelete(GrdSupplier);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdSupplier.Rows.Insert(GrdSupplier.CurrentRow.Index, DataGrid);
            }
        }

        private void GrdSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSupplier.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (CmbVendorType.Text == "Supplier" || CmbVendorType.Text == "Both")
                {
                    Callsearch("PONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.ShowDialog(this);
                }
                else if (CmbVendorType.Text == "Service Po")
                {
                    Callsearch("ServicePONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdSupplier_Enter(object sender, EventArgs e)
        {
            LblCustRowIns.Visible = true;
            LblCustHelp2.Visible = true;
            LblCustDelRow.Visible = true;
        }

        private void GrdSupplier_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GrdSupplier_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSupplier.CurrentCell.ColumnIndex == 6 || GrdSupplier.CurrentCell.ColumnIndex == 7 || GrdSupplier.CurrentCell.ColumnIndex == 5)
            {
                double PendQty = 0.00;
                if (BtnSubmit.Text == "&Submit")
                {
                    for (int i = 0; i < GrdSupplier.Rows.Count - 1; i++)
                    {

                        DataTable DT = new DataTable();
                        DT = BL.SelectGateInward(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text, "GatePndQtyCheck", TxtVendorCode.Text, Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value), TxtLocationCode.Text, "", "", Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value), Convert.ToString(GrdSupplier.Rows[i].Cells[7].Value));
                        if (DT.Rows.Count > 0)
                        {
                            PendQty = Convert.ToDouble(DT.Rows[0]["Pendingqty"]);
                            if (PendQty < Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value) && Convert.ToDouble(DT.Rows[0]["Pendingqty"]) > 0)
                            {
                                GrdSupplier.Rows[i].Cells[6].Value = "0.00";
                                MessageBox.Show("Available Po Pending Qty :" + PendQty + "  ");

                            }

                        }
                    }
                }

            }
        }

        

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void GrdScInward_DoubleClick(object sender, EventArgs e)
        {

            if (GrdScInward.CurrentCell.ColumnIndex == 1)
            {
                Callsearch("DCNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.Show(this);
            }
        }

        private void GrdScInward_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {

                if (GrdScInward.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("DCNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdScInward, 0, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdScInward.RowCount > 1)
                {
                    SW.STRowDelete(GrdScInward);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdScInward.Rows.Insert(GrdScInward.CurrentRow.Index, DataGrid);
            }
        }

        private void GrdScInward_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (GrdScInward.CurrentCell.ColumnIndex == 1 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("DCNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
            }

        }

        //private void GrdScInward_CellEnter(object sender, DataGridViewCellEventArgs e)
        //{
        //    if (GrdScInward.CurrentCell.ColumnIndex == 6)
        //    {
        //        if (BtnSubmit.Text == "&Submit")
        //        {

        //            for (int i = 0; i < GrdSupplier.Rows.Count - 1; i++)
        //            //for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
        //            {
        //                string PONo = Convert.ToString(GrdScInward.Rows[i].Cells[0].Value);
        //                string Order = SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PONo", PONo);

        //                if (Order == "0")
        //                {
        //                    if (Convert.ToDouble(GrdScInward.Rows[i].Cells[5].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value))
        //                    {
        //                        GrdScInward.Rows[i].Cells[6].Value = "0.00";
        //                        MessageBox.Show("Inward Quanlity is Greater than SC Po PndQty ");

        //                    }
        //                }

        //            }
        //        }
        //        else
        //        {
        //            // CheckDCPending();
        //        }
        //    }
        //    if (GrdScInward.CurrentCell.ColumnIndex == 8)
        //    {

        //        for (int j = 0; j < GrdScInward.Rows.Count - 1; j++)
        //        {
        //            if (Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value) != 0.00 || Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value) != 0)
        //            {
        //                string OPCode = Convert.ToString(GrdScInward.Rows[j].Cells[3].Value);
        //                //string flowprocessWeight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", OPCode);
        //                Double InwardQty = Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value);
        //                Double flowprocessWeight = Convert.ToDouble(GrdScInward.Rows[j].Cells[8].Value);
        //                Double flowprocessWeight1 = flowprocessWeight == null ? 0 : Convert.ToDouble(flowprocessWeight);
        //                Double weight1 = InwardQty * flowprocessWeight1;
        //                GrdScInward.Rows[j].Cells[8].Value = Math.Round(weight1, 4);
        //            }
        //        }
        //    }

        //}

        private void GrdScInward_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdScInward.CurrentCell.ColumnIndex == 6 || GrdScInward.CurrentCell.ColumnIndex == 7)
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
                    {
                        //string PONo = Convert.ToString(GrdScInward.Rows[i].Cells[0].Value);
                        //string Order = SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PONo", PONo);
                        //if (Order == "0" )
                        //{
                        if (Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[7].Value))
                        {
                            GrdScInward.Rows[i].Cells[7].Value = "0.00";
                            MessageBox.Show("Inward Quanlity is Greater than SC Po PndQty ");

                        }
                        //}
                    }
                }
                else
                {
                    for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
                    {
                        if (Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[7].Value))
                        {
                            GrdScInward.Rows[i].Cells[7].Value = "0.00";
                            MessageBox.Show("Inward Quanlity is Greater than SC Po PndQty ");

                        }
                        //CheckDCPending();
                    }
                }
            }

           // InwardQty();


         //String ColorCode = SW.SWGet_Name("dctype", "Tbl_scdchd", "DesMemoNo", FrmView.listvar);
         //   if (ColorCode == "Subcontractor Item")
         //   {
         //       //GrdScInward.Rows[RowCount1 - 1].DefaultCellStyle.BackColor = Color.Yellow;
         //       GrdScInward.CurrentRow.DefaultCellStyle.BackColor = Color.Yellow;
         //       //GrdScInward.CurrentRow.Cells[1].Style.BackColor = Color.Yellow;
         //   }
        }
        private void CheckDCPending()
        {
            String old = "", Pending = "";
            Double PendQty = 0.00;
            for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
            {
                old = SW.SWGet_NameThree("InwardQty", "Tbl_supGateInward", "PoNo", Convert.ToString(GrdScInward.Rows[i].Cells[0].Value), "ItemCode", Convert.ToString(GrdScInward.Rows[i].Cells[3].Value), "InwardNo", TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text);
                Pending = SW.SWGet_NameTwo("PndQty", "viwSCGateInward", "SubContPoNo", Convert.ToString(GrdScInward.Rows[i].Cells[0].Value), "RetItemCode", Convert.ToString(GrdScInward.Rows[i].Cells[3].Value));
                if (Pending == "")
                {
                    Pending = "0.0";
                }
                if (!string.IsNullOrEmpty(Pending) && !string.IsNullOrEmpty(old))
                {
                    PendQty = Convert.ToDouble(old) + Convert.ToDouble(Pending);
                }
                if (PendQty < Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value))
                {
                    GrdScInward.Rows[i].Cells[6].Value = "0.00";
                    MessageBox.Show("Available SCPO Pending Qty :" + PendQty + "  ");
                }
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (CmbVendorType.Text == "Both")
            {
                if (CmbType.Text == "Supplier")
                {
                    CmbSubType.Visible = false;
                    lblSubType.Visible = false;
                    GrpSc.Visible = false;
                    GrpSup.Visible = true;
                    LblVendorCode.Visible = true;
                    LblVendorName.Visible = true;
                    LblCusCode.Visible = false;
                    LblCusName.Visible = false;
                    GrdCust.Rows.Clear();
                    GrdSupplier.Rows.Clear();
                    GrdScInward.Rows.Clear();
                    TxtVendorCode.Clear();
                    TxtVendorName.Clear();
                }
                else if (CmbType.Text == "SubContractor")
                {
                    CmbSubType.Visible = true;
                    lblSubType.Visible = true;
                    GrpSc.Visible = true;
                    GrpSup.Visible = false;
                    LblVendorCode.Visible = true;
                    LblVendorName.Visible = true;
                    LblCusCode.Visible = false;
                    LblCusName.Visible = false;
                    GrdCust.Rows.Clear();
                    GrdSupplier.Rows.Clear();
                    GrdScInward.Rows.Clear();
                    TxtVendorCode.Clear();
                    TxtVendorName.Clear();
                }
            }

        }

        private void GrdCust_DoubleClick(object sender, EventArgs e)
        {


            if (CmbVendorType.Text != "Returnable GRN" || CmbVendorType.Text == "Petty Cash")
            {
                if (GrdCust.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }
            }



            else
            {

                if (GrdCust.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RetDcItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }
                if (GrdCust.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }
            }



            if (GrdCust.CurrentCell.ColumnIndex == 4)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.Show(this);
            }
        }

        private void GrdCust_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {

                if (CmbVendorType.Text != "Returnable GRN" || CmbVendorType.Text == "Petty Cash")
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.Show(this);
                    }

                }

                else
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("RetDcItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.Show(this);
                    }
                    if (GrdCust.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.Show(this);
                    }
                }


                if (GrdCust.CurrentCell.ColumnIndex == 4)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdCust, 0, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdCust.RowCount > 1)
                {
                    SW.STRowDelete(GrdCust);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdCust.Rows.Insert(GrdCust.CurrentRow.Index, DataGrid);
            }
        }

        private void GrdCust_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdCust.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (CmbVendorType.Text != "Returnable GRN" || CmbVendorType.Text == "Petty Cash")
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.ShowDialog(this);
                    }
                }

                else
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RetDcItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.ShowDialog(this);
                    }
                    if (GrdCust.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                        FrmV.Show(this);
                    }
                }
            }
            if (GrdCust.CurrentCell.ColumnIndex == 4 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
            }
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSupplier_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //if (GrdSupplier.CurrentCell.ColumnIndex == 6)
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //    }
                 
            //}

            if (GrdSupplier.CurrentCell.ColumnIndex == 6 || GrdSupplier.CurrentCell.ColumnIndex == 7 || GrdSupplier.CurrentCell.ColumnIndex == 5)
            {
                double PendQty = 0.00;
                if (BtnSubmit.Text == "&Submit")
                {
                    for (int i = 0; i < GrdSupplier.Rows.Count - 1; i++)
                    {
                        string itemcode = Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value);
                        DataTable DT = new DataTable();
                        DT = BL.SelectGateInward(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text, "GatePndQtyCheck", TxtVendorCode.Text, Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value), TxtLocationCode.Text, "", "", Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value), Convert.ToString(GrdSupplier.Rows[i].Cells[7].Value));
                        if (DT.Rows.Count > 0)
                        {
                            PendQty = Convert.ToDouble(DT.Rows[0]["Pendingqty"]);
                            if (PendQty < Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value) && Convert.ToDouble(DT.Rows[0]["Pendingqty"]) > 0)
                            {
                                GrdSupplier.Rows[i].Cells[6].Value = "0.00";
                                MessageBox.Show("Available Po Pending Qty :" + PendQty + "  ");

                            }

                        }


                        if (GrdSupplier.CurrentCell.ColumnIndex == 6)
                        {

                            string rev = SW.SWGet_NameTwo("Max(RevNo)", "Tbl_SupMat", "Itemcode", itemcode, "SupplierCode", TxtVendorCode.Text);

                            string contypes = SW.SWGet_NameThree("Type", "Tbl_SupMat", "Itemcode", itemcode, "SupplierCode", TxtVendorCode.Text, "RevNo", rev);

                            if (contypes == "Conversion")
                            {

                                GrdSupplier.Rows[i].Cells[9].Value = " ";
                                int revcount = SW.SWGetMaxCodeThree("Tbl_SupMat", "RevNo", "Itemcode", itemcode, "Type", "Conversion", "SupplierCode", TxtVendorCode.Text);

                                revcount = revcount - 1;
                                //double ConQty = Convert.ToDouble(SW.SWGet_NameThree("ConversionQty", "Tbl_SupMat", "Itemcode", itemcode, "Type", "Conversion", "Revno", Convert.ToString(revcount)));
                                double ConQty = Convert.ToDouble(SW.SWGet_NameFour("ConversionQty", "Tbl_SupMat", "Itemcode", itemcode, "Type", "Conversion", "Revno", Convert.ToString(revcount), "SupplierCode", TxtVendorCode.Text));
                         
                                
                                double InQty = Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value);

                                double Conversion = InQty / ConQty;

                                string uom = SW.SWGet_NameThree("UOM", "Tbl_SupMat", "Itemcode", itemcode, "SupplierCode", TxtVendorCode.Text, "RevNo", rev);

                                if (uom != "MTRS")
                                {
                                   GrdSupplier.Rows[i].Cells[9].Value = Convert.ToInt32(Math.Ceiling(Convert.ToDouble(Conversion)));
                                   
                                }
                                else
                                {
                                    GrdSupplier.Rows[i].Cells[9].Value = Math.Round(Convert.ToDecimal(Conversion), 4);
                                }
                            }
                            else
                            {
                                GrdSupplier.Rows[i].Cells[9].Value = " ";
                                int revcount = SW.SWGetMaxCode1("Tbl_SupMat", "RevNo", "Itemcode", itemcode, "", "");

                                revcount = revcount - 1;




                                string conQtyStr = SW.SWGet_NameTwo(
                                    "ConversionQty",
                                    "Tbl_SupMat",
                                    "Itemcode",
                                    itemcode,
                                    "RevNo",
                                    Convert.ToString(revcount));

                                if (string.IsNullOrEmpty(conQtyStr) || conQtyStr == "0" || conQtyStr == "0.00")
                                {
                                    GrdSupplier.Rows[i].Cells[9].Value =
                                        Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value);
                                }
                                else
                                {
                                    double ConQty = Convert.ToDouble(conQtyStr);
                                    double InQty = Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value);
                                    double Conversion = InQty / ConQty;
                                    GrdSupplier.Rows[i].Cells[9].Value = Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value);
                                }



                            }

                        }
                    }
                }

            }
        }

        private void GrdScInward_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdScInward.CurrentCell.ColumnIndex == 6 || GrdScInward.CurrentCell.ColumnIndex == 8)
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
                    {

                        string PONo = Convert.ToString(GrdScInward.Rows[i].Cells[0].Value);
                        string Order = SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PONo", PONo);
                        string OPCode = Convert.ToString(GrdScInward.Rows[i].Cells[3].Value);
                        //string flowprocessWeight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", OPCode);
                        //  string flowprocessWeight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", OPCode);
                        int Revno = SW.SWGetMaxCode("Tbl_SubOpMap", "RevNo", "", "SubContractCode", TxtVendorCode.Text, "");
                        String flowprocessWeight = SW.SWGet_NameThree("WeightSQM", "Tbl_SubOpMap", "SubContractCode", TxtVendorCode.Text, "ProductCode" + " + '-' + " + "OperationCode", OPCode, "Revno", Convert.ToString(Revno - 1));
                        //if ((Convert.ToDouble(flowprocessWeight = "0.00")) && (flowprocessWeight == ""))
                        //{
                        //    //string flowprocessWeight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", OPCode);
                        //}

                        if (Order == "0")
                        {
                            if (Convert.ToDouble(GrdScInward.Rows[i].Cells[5].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value))
                            {
                                GrdScInward.Rows[i].Cells[6].Value = "0.00";
                                MessageBox.Show("Inward Quantity is Greater than DC Pending Qty ");

                            }
                        }

                        Double Weight = Convert.ToDouble(GrdScInward.Rows[i].Cells[8].Value);
                        Double Norms = Convert.ToDouble(GrdScInward.Rows[i].Cells[9].Value);
                        Double Qty3 = Weight / Norms;
                        GrdScInward.Rows[i].Cells[7].Value = Math.Round(Qty3, 2);
                        if (Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[7].Value))
                        {
                            GrdScInward.Rows[i].Cells[7].Value = "0.00";
                            MessageBox.Show("Inward Quantity is Greater than DC Pending Qty ");
                            return;

                        }

                        //if (Convert.ToString(GrdScInward.Rows[i].Cells[0].Value) != "Scrap")
                        //{
                        //    Double InwardQty = Convert.ToDouble(GrdScInward.Rows[i].Cells[7].Value);
                        //    if (Convert.ToString(flowprocessWeight) != "")
                        //    {
                        //        Double flowprocessWeight1 = Convert.ToDouble(flowprocessWeight);
                        //        Double weight1 = InwardQty * flowprocessWeight1;
                        //        GrdScInward.Rows[i].Cells[8].Value = Math.Round(weight1, 4);
                        //    }
                        //}





                    }
                }
                else
                {
                    for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
                    {
                        if (Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[7].Value))
                        {
                            GrdScInward.Rows[i].Cells[7].Value = "0.00";
                            MessageBox.Show("Inward Quanlity is Greater than SC Po PndQty ");

                        }
                        //CheckDCPending();
                    }
                    //CheckDCPending();
                }



                //String ColorCode = SW.SWGet_Name("dctype", "Tbl_scdchd", "DesMemoNo", FrmView.listvar);
                // if (ColorCode == "Subcontractor Item")
                // {
                //     //GrdScInward.Rows[RowCount1 - 1].DefaultCellStyle.BackColor = Color.Yellow;
                //     GrdScInward.CurrentRow.DefaultCellStyle.BackColor = Color.Yellow;
                //     //GrdScInward.CurrentRow.Cells[1].Style.BackColor = Color.Yellow;
                // }
            }






        }

        private bool SubmitCheckDCPending()
        {
            bool DCPending = true;
            String Pending = "";
            Double PendQty = 0.00;
            for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
            {
                string PONo = Convert.ToString(GrdScInward.Rows[i].Cells[0].Value);
                string Order = SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PONo", PONo);
                // old = SW.SWGet_NameThree("InwardQty", "Tbl_SCGateInward", "DCNo", Convert.ToString(GrdScInward.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdScInward.Rows[i].Cells[2].Value), "RetItemCode", Convert.ToString(GrdScInward.Rows[i].Cells[3].Value));
                Pending = SW.SWGet_NameTwo("PndQty", "viwSCGateInward", "SubContPoNo", Convert.ToString(GrdScInward.Rows[i].Cells[0].Value), "RetItemCode", Convert.ToString(GrdScInward.Rows[i].Cells[2].Value));
                PendQty = Convert.ToDouble(Pending);

                if (Order == "0")
                {
                    if (PendQty < Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value))
                    {
                        GrdScInward.Rows[i].Cells[6].Value = "0.00";
                        MessageBox.Show("Available SCPO Pending Qty :" + PendQty + "  ");
                        DCPending = false;
                    }
                    else
                    {
                        DCPending = true;
                    }
                }
            }
            return DCPending;
        }


        private bool SubmitCheckPoPending()
        {
            bool PoPending = true;
            String old = "", Pending = "";
            Double PendQty = 0.00;

            for (int i = 0; i < GrdSupplier.Rows.Count - 1; i++)
            {
                 DataTable DT = new DataTable();
                 DT = BL.SelectGateInward(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text, "GatePndQtyCheck", TxtVendorCode.Text, Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value), TxtLocationCode.Text, "", "", Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value), Convert.ToString(GrdSupplier.Rows[i].Cells[7].Value));
                if (DT.Rows.Count > 0)
                {
                        PendQty = Convert.ToDouble(DT.Rows[0]["Pendingqty"]);  
                      
                        if (PendQty   < Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value) && Convert.ToDouble(DT.Rows[0]["Pendingqty"])>0)
                        {
                            GrdSupplier.Rows[i].Cells[6].Value = "0.00";
                            MessageBox.Show("Available Po Pending Qty :" + PendQty + "  ");
                            PoPending = false;
                        }
                    
                }
             }
                   
            
            return PoPending;
        }

        private bool SubmitCheckServicePoPending()
        {
            bool PoPending = true;
            String old = "", Pending = "";
            Double PendQty = 0.00;

            for (int i = 0; i < GrdSupplier.Rows.Count - 1; i++)
            {
                string PONo = Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value);
                string Order = SW.SWGet_Name("ChkOpen", "Tbl_POSupplierHd", "PoNo", PONo);
                //old = SW.SWGet_NameTwo("InwardQty", "Tbl_supGateInward", "PoNo", Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value), "ItemCode", Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value));
                SW.SWGet_NameThree("PndQty", "ViwPoGrnPndschedule", "PoNo", Convert.ToString(GrdSupplier.Rows[i].Cells[0].Value), "ItemCode", Convert.ToString(GrdSupplier.Rows[i].Cells[2].Value), "ScheduleNo", Convert.ToString(GrdSupplier.Rows[i].Cells[7].Value));
                if (Pending != "")
                {
                    PendQty = Convert.ToDouble(Pending);
                }
                else
                {
                    PendQty = 0.00;
                }


                if (String.IsNullOrEmpty(old))
                {
                    old = "0";
                }
                if (Order == "0")
                {
                    if (PendQty < Convert.ToDouble(GrdSupplier.Rows[i].Cells[6].Value))
                    {
                        GrdSupplier.Rows[i].Cells[6].Value = "0.00";
                        MessageBox.Show("Available Po Pending Qty :" + PendQty + "  ");
                        PoPending = false;
                    }
                }
            }
            return PoPending;
        }

        private void CmbCustType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbCustType.Text == "Without Part")
            {

                GrdCust.Columns[4].Visible = false;
            }
            else
            {
                GrdCust.Columns[4].Visible = true;
            }
        }

        private void GrdCust_Enter(object sender, EventArgs e)
        {
            LblCustRowIns.Visible = true;
            LblCustHelp2.Visible = true;
            LblCustDelRow.Visible = true;
        }

        private void GrdCust_Leave(object sender, EventArgs e)
        {
            LblCustRowIns.Visible = false;
            LblCustHelp2.Visible = false;
            LblCustDelRow.Visible = false;
        }

        private void GrdCust_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCust);
        }

        private void GrdCust_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCust);
        }

        private void GrdScInward_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdScInward);
        }

        private void GrdScInward_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdScInward);
        }

        private void GrdScInward_Enter(object sender, EventArgs e)
        {
            LblCustRowIns.Visible = true;
            LblCustHelp2.Visible = true;
            LblCustDelRow.Visible = true;
        }

        private void GrdScInward_Leave(object sender, EventArgs e)
        {
            LblCustRowIns.Visible = false;
            LblCustHelp2.Visible = false;
            LblCustDelRow.Visible = false;
            

               
                    for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
                    { 
                        if (Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[7].Value))
                        {
                            GrdScInward.Rows[i].Cells[7].Value = "0.00";
                            MessageBox.Show("Inward Quanlity is Greater than SC Po PndQty ");

                        }
                        
                    }
                
            
        }

        private void GrdSupplier_Leave(object sender, EventArgs e)
        {
            LblCustRowIns.Visible = false;
            LblCustHelp2.Visible = false;
            LblCustDelRow.Visible = false;
        }

        private void GrdSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSupplier);
        }

        private void GrdSupplier_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSupplier);
        }

        private void GrdGateInward_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdGateInward);
        }

        private void GrdGateInward_Sorted_1(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdGateInward);
        }

        private void LblPurchaseBy_Click(object sender, EventArgs e)
        {

        }

        private void TxtPurchaseByName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PurchaseBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtPurchaseByName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PurchaseBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtPurchaseByName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PurchaseBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void CmbVendorType_SelectionChangeCommitted(object sender, EventArgs e)
        {

        }

        private void CmbSubType_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (CmbType.Text == "SubContractor" || CmbVendorType.Text == "SubContractor")
            {
                if (CmbSubType.Text == "With Process")
                {
                    CmbSubType.Visible = true;
                    lblSubType.Visible = true;
                    CmbCustType.SelectedIndex = -1;
                    GrpSc.Visible = true;
                    GrpSup.Visible = false;
                    GrpCustomer.Visible = false;
                    LblVendorCode.Visible = true;
                    LblVendorName.Visible = true;
                    LblCusCode.Visible = false;
                    LblCusName.Visible = false;
                    CmbCustType.Visible = false;
                    CmbRetGrn.Visible = false;
                    CmbRetGrn.SelectedIndex = -1;
                    GrdCust.Rows.Clear();
                    GrdSupplier.Rows.Clear();
                    GrdScInward.Rows.Clear();
                    GrdScInward.Columns[0].HeaderText = "Material Type";
                   // GrdScInward.Columns[0] = "RM/EndBit";
                    GrdScInward.Columns[1].HeaderText = "DC No";
                    TxtVendorCode.BackColor = Color.White;
                    TxtVendorName.BackColor = Color.LightGray;
                    TxtDcDate.Enabled = true;
                    TxtDcNo.Enabled = true;
                    TxtBillDate.Enabled = true;
                    TxtBillNo.Enabled = true;
                 //   DTP4.Enabled = true;
                 //   DTP5.Enabled = true;
                    TxtDcDate.BackColor = Color.White;
                    TxtDcNo.BackColor = Color.White;
                    TxtBillDate.BackColor = Color.White;
                    TxtBillNo.BackColor = Color.White;
                    TxtPurchaseByCode.Visible = false;
                    TxtPurchaseByName.Visible = false;
                    LblPurchaseBy.Visible = false;
                    if (CmbVendorType.Text == "Both")
                    {
                        LblType.Visible = true;
                        CmbType.Visible = true;
                        //  CmbCustType.SelectedIndex = -1;
                    }
                    else
                    {
                        LblType.Visible = false;
                        CmbType.Visible = false;
                        CmbType.SelectedIndex = -1;
                    }
                }
                else if (CmbSubType.Text == "WithOut Process")
                {
                    CmbSubType.Visible = true;
                    lblSubType.Visible = true;
                    CmbCustType.SelectedIndex = -1;
                    LblType.Visible = false;
                    CmbType.Visible = false;
                    GrpSc.Visible = true;
                    GrpSup.Visible = false;
                    GrpCustomer.Visible = false;
                    LblVendorCode.Visible = true;
                    LblVendorName.Visible = true;
                    LblCusCode.Visible = false;
                    LblCusName.Visible = false;

                    CmbCustType.SelectedIndex = -1;
                    CmbCustType.Visible = false;
                    CmbRetGrn.Visible = false;
                    CmbRetGrn.SelectedIndex = -1;
                    GrdCust.Rows.Clear();
                    GrdSupplier.Rows.Clear();
                    GrdScInward.Rows.Clear();
                    GrdScInward.Columns[0].HeaderText = "Material Type";
                    GrdScInward.Columns[1].HeaderText = "DC No";
                    //GridView1.DataSource = dt;
                    //GridView1.DataBind();
                    //DataGridViewComboBoxColumn cmb = new DataGridViewComboBoxColumn();
                    //cmb.Name = "cmb";
                    //cmb.MaxDropDownItems = 1;
                    //cmb.Items.Add("RM/EndBit");
                    ////cmb.Items.Add("Scrap");
                    //GrdScInward.DataSource = cmb;
                    //GrdScInward.DataBind();
                    //GrdScInward.Items.Insert(0, new ListItem("RM/EndBit", "0"));  
                   // DataGridViewComboBoxColumn cmb = new DataGridViewComboBoxColumn();
                   //// cmb.HeaderText = "Type";
                   // cmb.Name = "cmb";
                   // cmb.MaxDropDownItems = 2;
                   // cmb.Items.Add("RM/EndBit");
                   // cmb.Items.Add("Scrap");
                    //GrdScInward.Columns.Add(cmb);
                    //for (int i = 0; i < GrdScInward.Rows.Count; i++)
                    //{

                    //    DataControlFieldCell cell = GrdScInward.Rows[i].Cells[0] as DataControlFieldCell;
                    //    if (cell.Text != cmb.SelectedItem.Value)
                    //        GrdScInward.Rows[i].Visible = false;
                    //}
                    //cell.Items.Insert(comboBoxListItemIndex, "RM/EndBit");
                   // object[] obj = new object[] { "RM/EndBit", "Scrap"};
                    //GrdScInward.Columns[0].CellType. = obj;

                    //DataGridViewComboBoxColumn cb = new DataGridViewComboBoxColumn();

                    //GrdScInward.Columns.Insert(0, cb);

                    //cb.Items.AddRange(obj);

                    //cb.Items.Clear();

                    //cb.Items.AddRange(obj);
                    //string value = DataGridView.Rows[RowIndex].Cells[ColumnIndex].Value.ToString();

                    //if (GrdScInward.Rows[RowIndex].Cells[ColumnIndex] is DataGridViewComboBoxCell && !string.IsNullOrEmpty(value))
                    //{
                    //     List<ListItem> items = ((DataGridViewComboBoxCellDataGridView.Rows[RowIndex].Cells[e.ColumnIndex]).Items.Cast<ListItem>().ToList());
                    //     ListItem item = items.Find(i => i.Value.Equals(value));
                    //}

                    //DataGridViewComboBoxColumn cmb = new DataGridViewComboBoxColumn();
                    //cmb.HeaderText = "Type";
                    //cmb.Name = "cmb";
                    //cmb.MaxDropDownItems = 2;
                    //cmb.Items.Add("RM/EndBit");
                    //cmb.Items.Add("Scrap");
                    //GrdScInward.Columns.Add(cmb);
                    //GrdScInward.Columns[0] = cmb;
                    

                 //   DataGridViewComboBoxCell ComboBoxCell2 = new DataGridViewComboBoxCell();
                   // ComboBoxCell2.Items.AddRange(new string[] { "RM/EndBit", "Scrap" });
                    //DataGridViewComboBoxColumn theColumn = (DataGridViewComboBoxColumn)this.YourDataGrid.Column("YourColumn");
                    //theColumn.Items.Add("NewItem");
                    //theColumn.Items.Add("NewItem2");
                    //this.GrdScInward.Columns[0]. = ComboBoxCell2;
                    //((DataGridViewComboBoxColumn)GrdScInward.Columns[0]).DataSource = ComboBoxCell2;
                    //this.GrdScInward[0,1] = ComboBoxCell2;
                   // private DataGridView dataGridView1 = new DataGridView();
                    //DataGridViewComboBoxColumn comboBoxColumn = new DataGridViewComboBoxColumn();
                    //comboBoxColumn.Items.AddRange("RM / EndBit", "Scrap");
                    //comboBoxColumn.ValueType = typeof(String);
                    //GrdScInward.Columns.Add(comboBoxColumn);
                    //GrdScInward.EditingControlShowing += new DataGridViewEditingControlShowingEventHandler(GrdScInward_EditingControlShowing);
                    //GrdScInward.Columns[0].CellType.
                    //GrdScInward.Columns[0].CellType.
                    //Cbotooltype.Items.Clear();
                    //Cbotooltype.Items.Add("Euro Tooling");
                    //Cbotooltype.Items.Add("Special Tooling");
                    //GrdScInward.Columns.Add(cmbCol);

                    TxtVendorCode.BackColor = Color.White;
                    TxtVendorName.BackColor = Color.LightGray;
                    TxtDcDate.Enabled = true;
                    TxtDcNo.Enabled = true;
                    TxtBillDate.Enabled = true;
                    TxtBillNo.Enabled = true;
                 //   DTP4.Enabled = true;
                 //   DTP5.Enabled = true;
                    TxtDcDate.BackColor = Color.White;
                    TxtDcNo.BackColor = Color.White;
                    TxtBillDate.BackColor = Color.White;
                    TxtBillNo.BackColor = Color.White;
                    TxtPurchaseByCode.Visible = false;
                    TxtPurchaseByName.Visible = false;
                    LblPurchaseBy.Visible = false;

                    if (CmbVendorType.Text == "Both")
                    {
                        LblType.Visible = true;
                        CmbType.Visible = true;
                        //  CmbCustType.SelectedIndex = -1;
                    }
                    else
                    {
                        LblType.Visible = false;
                        CmbType.Visible = false;
                        CmbType.SelectedIndex = -1;
                    }
                }

            }
        }


        private void ShowPrintReports(string GateInward)
        {
            if (CmbVendorType.Text == "Supplier" || CmbVendorType.Text == "SubContractor" || CmbVendorType.Text == "Both")
            {
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GateInwardSupplier.rpt", ("({Tbl_GateInward.InwardNo} = '") + GateInward + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
            }
            else if (CmbVendorType.Text == "Customer" || CmbVendorType.Text == "Sales Return")
            {
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GateInwardCustomer.rpt", ("({Tbl_GateInward.InwardNo} = '") + GateInward + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
            }
            else if (CmbVendorType.Text == "Returnable GRN")
            {
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GateInwardRetGRN.rpt", ("({Tbl_GateInward.InwardNo} = '") + GateInward + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
            }
            else if (CmbVendorType.Text == "Petty Cash")
            {
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GateInwardCustomer.rpt", ("({Tbl_GateInward.InwardNo} = '") + GateInward + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
            }
            else if (CmbVendorType.Text == "Service Po")
            {
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GateInwardSupplie.rpt", ("({Tbl_GateInward.InwardNo} = '") + GateInward + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
            }


        }

        private void GrdSupplier_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void CmbRetGrn_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbVendorType.Text == "Returnable GRN" && CmbRetGrn.Text == "Against GRN")
            {

                GrdCust.Columns[0].Visible = false;
                GrdCust.Columns[1].Visible = false;
                // GrdCust.Columns[6].Visible = true;

            }
            

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateInwardItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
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

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
                TxtItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInwardItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInwardItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtItemCode.Text.Length == 0)
            {
                TxtItemCode.Text = "Press F1 For Choose";
                TxtItemCode.ForeColor = Color.Gray;

            }
        }

        private void DtpEway_ValueChanged(object sender, EventArgs e)
        {
            TxtEbillDate.Text = Convert.ToDateTime(DtpEway.Text).ToString("dd/MM/yyyy");
        }

        private void TxtEbillDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEbillDate);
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

        private void TxtEbillDate_Leave(object sender, EventArgs e)
        {
           
            if (TxtEbillDate.Text != "")
            {
                if (TxtEbillDate.TextLength < 10)
                {
                    SW.IsDate(TxtEbillDate.Text);
                    TxtEbillDate.Clear();
                    TxtEbillDate.Focus();
                }
                //else
                ////{
                //    //if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                //    //{
                //    //    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                //    //    {
                //    //        TxtOurRefDt.Text = "";
                //    //        TxtOurRefDt.Focus();
                //    //    }

                //    //}
                //    //else
                //    {
                //        MessageBox.Show("Invalid Date");
                //    }
                // }
            }
        }

        private void BtnListpo_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtVendorCode.Text == "")
                {
                    MessageBox.Show("Kindly please select the VendorCode !", SW.strCompanyName);
                    TxtVendorCode.Focus();
                    return;
                }

                PnlPoselect.Visible = true;
                PnlPoselect.BringToFront();
                GrpPoSelect.Visible = true;
                GrpPoSelect.BringToFront();
                GrdPoItem.Visible = true;
                GrdPoItem.BringToFront();
                GrdPoItem.Rows.Count = 1;
                GrdPoItem.Rows.Count = 2;

                DataTable podt = new DataTable();
                podt = BL.SelectGateInward("", "SelSupPo", TxtVendorCode.Text, "", TxtLocationCode.Text, "", "", "", MdlAuto.StrAccYearNew);

                if (podt.Rows.Count > 0)
                {
                    for (int i = 0; i < podt.Rows.Count; i++)
                    {
                        GrdPoItem.Rows.Add();
                        GrdPoItem[i + 1, 1] = podt.Rows[i]["PONo"].ToString();
                        GrdPoItem[i + 1, 2] = Convert.ToDateTime(podt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                        GrdPoItem[i + 1, 3] = podt.Rows[i]["ItemCode"].ToString();
                        GrdPoItem[i + 1, 4] = podt.Rows[i]["CustomerPartNo"].ToString();
                        GrdPoItem[i + 1, 5] = podt.Rows[i]["Itemname"].ToString();
                        GrdPoItem[i + 1, 6] = podt.Rows[i]["PndQty"].ToString();
                        GrdPoItem[i + 1, 7] = podt.Rows[i]["ScheduleNo"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdPoItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                PnlPoselect.Visible = false;
                PnlPoselect.SendToBack();
                GrpPoSelect.Visible = false;
                GrpPoSelect.SendToBack();
                GrdPoItem.Visible = false;
                GrdPoItem.SendToBack();
                TxtPoNo.Clear();
                GrdSupplier.Rows.Clear();
                DataTable dt = new DataTable();
                DataTable DtItem = new DataTable();
                DataRow DRow = null;
                dt.Columns.Add(new DataColumn("PoNo", typeof(string)));
                dt.Columns.Add(new DataColumn("PoDate", typeof(string)));
                dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                dt.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
                dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
                dt.Columns.Add(new DataColumn("PndQty", typeof(string)));
                dt.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
                for (int i = 1; i < GrdPoItem.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GrdPoItem[i, 8]) == true)
                    {
                        if (Convert.ToString(GrdPoItem[i, 1]) != "")
                        {
                            DRow = dt.NewRow();
                            DRow["PoNo"] = Convert.ToString(GrdPoItem[i, 1]);
                            DRow["PoDate"] = Convert.ToString(GrdPoItem[i, 2]);
                            DRow["ItemCode"] = Convert.ToString(GrdPoItem[i, 3]);
                            DRow["CustomerPartNo"] = Convert.ToString(GrdPoItem[i, 4]);
                            DRow["ItemName"] = Convert.ToString(GrdPoItem[i, 5]);
                            DRow["PndQty"] = Convert.ToString(GrdPoItem[i, 6]);
                            DRow["ScheduleNo"] = Convert.ToString(GrdPoItem[i, 7]);
                            dt.Rows.Add(DRow);
                            DtItem = dt;
                        }
                    }
                }

                if (DtItem.Rows.Count > 0)
                {
                    for (int i = 0; i < DtItem.Rows.Count; i++)
                    {
                        GrdSupplier.Rows.Add();
                        GrdSupplier.Rows[i].Cells[0].Value = DtItem.Rows[i]["PoNo"].ToString();
                        GrdSupplier.Rows[i].Cells[1].Value = Convert.ToDateTime(DtItem.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                        GrdSupplier.Rows[i].Cells[2].Value = DtItem.Rows[i]["ItemCode"].ToString();
                        GrdSupplier.Rows[i].Cells[3].Value = DtItem.Rows[i]["CustomerPartNo"].ToString();
                        GrdSupplier.Rows[i].Cells[4].Value = DtItem.Rows[i]["ItemName"].ToString();
                        GrdSupplier.Rows[i].Cells[5].Value = DtItem.Rows[i]["PndQty"].ToString();
                        GrdSupplier.Rows[i].Cells[7].Value = DtItem.Rows[i]["ScheduleNo"].ToString();


                        GrdSupplier.Rows[i].Cells[8].Value = SW.SWGet_Name("UOM", "Tbl_POSupplierdt", "PoNo", DtItem.Rows[i]["PoNo"].ToString());
                    }
                }
                SW.SWRowHeaderNo(GrdSupplier);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SelectPONo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SelectPONo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SelectPONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                String PoNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < GrdPoItem.Rows.Count - 1; i++)
                {
                    PoNo = Convert.ToString(GrdPoItem[i + 1, 1]);
                    if ((PoNo).ToUpper() == (TxtPoNo.Text).ToUpper())
                    {
                        GrdPoItem.Select(i + 1, 1);
                        count = count + 1;
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String PoNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < GrdPoItem.Rows.Count - 1; i++)
                {
                    PoNo = Convert.ToString(GrdPoItem[i + 1, 1]);
                    if ((PoNo).ToUpper() == (TxtPoNo.Text).ToUpper())
                    {
                        GrdPoItem.Select(i + 1, 1);
                        count = count + 1;
                        CellStyle cs = GrdPoItem.Styles.Add("First");
                        cs.BackColor = Color.LightGreen;
                        GrdPoItem[i + 1, 8] = true;
                        GrdPoItem.SetCellStyle(i + 1, 1, cs);
                        GrdPoItem.SetCellStyle(i + 1, 2, cs);
                        GrdPoItem.SetCellStyle(i + 1, 3, cs);
                        GrdPoItem.SetCellStyle(i + 1, 4, cs);
                        GrdPoItem.SetCellStyle(i + 1, 5, cs);
                        GrdPoItem.SetCellStyle(i + 1, 6, cs);
                        GrdPoItem.SetCellStyle(i + 1, 7, cs);
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSelAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSelAll.Checked == true)
                {
                    int i = 0;
                    int grdcount = GrdPoItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        GrdPoItem[i + 1, 8] = true;
                        i++;
                    }
                }
                else
                {
                    int i = 0;
                    int grdcount = GrdPoItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        GrdPoItem[i + 1, 8] = false;
                        i++;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void GrdScInward_btn_Click(object sender, DataGridViewCellEventArgs e)
        //{
        //    if (GrdScInward.CurrentCell.ColumnIndex == 0)
        //    {
        //        if (CmbSubType.Text == "With Process")
        //        {
        //            DataGridViewComboBoxColumn cmb = new DataGridViewComboBoxColumn();
        //            cmb.HeaderText = "Type";
        //            cmb.Name = "Type";
        //            cmb.MaxDropDownItems = 2;
        //            cmb.Items.Contains("RM/EndBit");
        //            cmb.Items.Add("Scrap");
        //            GrdScInward.Columns.Add(cmb);
        //            //GrdScInward.Columns["Type"].DisplayIndex = 0;
        //        }
        //    }
        //  //String  ColorCode = SW.SWGet_Name("dctype", "Tbl_scdchd", "DesMemoNo", FrmView.listvar);
        //  //  if (ColorCode == "Subcontractor Item")
        //  //  {
        //  //      //GrdScInward.Rows[RowCount1 - 1].DefaultCellStyle.BackColor = Color.Yellow;
        //  //      GrdScInward.CurrentRow.DefaultCellStyle.BackColor = Color.Yellow;
        //  //      //GrdScInward.CurrentRow.Cells[1].Style.BackColor = Color.Yellow;
        //  //  }
        //}

        private void GrdScInward_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
            
        }

        private void GrdScInward_Click(object sender, EventArgs e)
        {
            if (GrdScInward.CurrentCell.ColumnIndex == 0)
            {
                if (CmbSubType.Text == "With Process")
                {
                    DataGridViewComboBoxColumn cmb = new DataGridViewComboBoxColumn();
                    cmb.HeaderText = "Type";
                    cmb.Name = "Type";
                    cmb.MaxDropDownItems = 2;
                    cmb.Items.Contains("RM/EndBit");
                    cmb.Items.Add("Scrap");
                    GrdScInward.Columns.Add(cmb);
                    //GrdScInward.Columns["Type"].DisplayIndex = 0;
                }
            }
        }

        private void GrdScInward_MouseDown(object sender, MouseEventArgs e)
        {
            DataGridView.HitTestInfo info = this.GrdScInward.HitTest(e.X, e.Y);
            if (info.Type == DataGridViewHitTestType.Cell)
            {
                switch (info.ColumnIndex)
                {
                    case 0:
                        this.GrdScInward.CurrentCell = this.GrdScInward.Rows[info.RowIndex].Cells[info.ColumnIndex];
                        DataGridViewComboBoxCell ContactCombo = (DataGridViewComboBoxCell)(this.GrdScInward.Rows[info.RowIndex].Cells[info.ColumnIndex]);
                        ContactCombo.Items.Clear();
                        if (CmbSubType.SelectedItem == "With Process")
                        {
                            ContactCombo.Items.Add("Component");
                            ContactCombo.Items.Add("Scrap");
                        }
                        if (CmbSubType.SelectedItem == "WithOut Process")
                        {
                            ContactCombo.Items.Add("Component");
                            ContactCombo.Items.Add("Scrap");
                        }
                        break;
                    default:
                        break;
                }
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtDcDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtBillDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }









        private void InwardQty()
        {
            Double InwardQty = 0.000, flowprocessWeight = 0.000, flowprocessWeight1 = 0.000, weight1 = 0.000;
            for (int j = 0; j < GrdScInward.Rows.Count - 1; j++)
            {
                if (Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value) != 0.00 || Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value) != 0)
                {
                    InwardQty = Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value);
                    flowprocessWeight = Convert.ToDouble(GrdScInward.Rows[j].Cells[11].Value);
                    flowprocessWeight1 = flowprocessWeight == null ? 0 : Convert.ToDouble(flowprocessWeight);
                    weight1 = InwardQty * flowprocessWeight1;
                    GrdScInward.Rows[j].Cells[8].Value = Math.Round(weight1, 4);
                }
            }
        }

        private void GrdScInward_CellEnter_1(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdScInward.CurrentCell.ColumnIndex == 6)
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    for (int i = 0; i < GrdSupplier.Rows.Count - 1; i++)
                    //for (int i = 0; i < GrdScInward.Rows.Count - 1; i++)
                    {
                        string PONo = Convert.ToString(GrdScInward.Rows[i].Cells[0].Value);
                        string Order = SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PONo", PONo);

                        if (Order == "0")
                        {
                            if (Convert.ToDouble(GrdScInward.Rows[i].Cells[5].Value) < Convert.ToDouble(GrdScInward.Rows[i].Cells[6].Value))
                            {
                                GrdScInward.Rows[i].Cells[6].Value = "0.00";
                                MessageBox.Show("Inward Quanlity is Greater than SC Po PndQty ");

                            }
                        }

                    }
                }
                else
                {
                    // CheckDCPending();
                }
            }
            if (GrdScInward.CurrentCell.ColumnIndex == 8)
            {

                for (int j = 0; j < GrdScInward.Rows.Count - 1; j++)
                {
                    if (Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value) != 0.00 || Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value) != 0)
                    {
                        string OPCode = Convert.ToString(GrdScInward.Rows[j].Cells[3].Value);
                        string flowprocessWeight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", OPCode);
                        Double InwardQty = Convert.ToDouble(GrdScInward.Rows[j].Cells[7].Value);
                      //  Double flowprocessWeight = Convert.ToDouble(GrdScInward.Rows[j].Cells[8].Value);

                      

                        Double flowprocessWeight1 = flowprocessWeight == null ? 0 : Convert.ToDouble(flowprocessWeight);
                        Double weight1 = InwardQty * flowprocessWeight1;
                        GrdScInward.Rows[j].Cells[8].Value = Math.Round(weight1, 4);
                    }
                }
            }

        }

        private void LblDate_Click(object sender, EventArgs e)
        {

        }

        private void textBox3_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SelectItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox3_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SelectItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SelectItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void textBox3_TextChanged(object sender, EventArgs e)
        {
            HighlightItemCode(textBox3.Text.Trim());
        }


    }

}
