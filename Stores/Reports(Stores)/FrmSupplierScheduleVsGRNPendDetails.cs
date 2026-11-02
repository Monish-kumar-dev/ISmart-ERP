using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSupplierScheduleVsGRNPendDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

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

        public FrmSupplierScheduleVsGRNPendDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                    GrdPOFlx.Rows = 1;
                    TxtLocCode.Focus();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    if (TxtLocCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    }
                    CmbType.SelectedIndex = 0;
                    CmbGeneralType.Text = "Supplier";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void Callsearch(String _strOpt)
        //{
        //    try
        //    {
        //        switch (_strOpt)
        //        {
        //            case "ItemCode":
        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.SupCode='" + TxtSuppCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwPoVsGrnPend a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
                          
        //                break;

        //            case "PoNo":

        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where   A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.PoNo,b.PoDate from ViwPoVsGrnPend a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "PoNo", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
                        
        //                break;

        //            case "SupplierCode":
        //                if (CmbType.Text == "Summary")
        //                {

        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.SupCode,b.PartyName from ViwPoVsGrnPend a,Tbl_VendorHd b where a.SupCode=b.PartyCode and a.PendingQty>0 ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "SupplierCode", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
        //                break;

        //            case "Location":
        //                SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                break;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //public void Callsearch(String _strOpt)
        //{
        //    try
        //    {
        //        switch (_strOpt)
        //        {
        //            case "ItemCode":
        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text == "")
        //                    {
        //                        //SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("select DISTINCT b.ItemCode,c.ItemName,a.SupplierCode,c.CustomerPartNo  from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c where a.LocationCode=b.LocationCode  and  A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and b.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupplierCode", "Supplier Code", "c.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT b.ItemCode,c.ItemName,a.SupplierCode,c.CustomerPartNo  from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c where a.LocationCode=b.LocationCode  and  A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.SupplierCode='" + TxtSuppCode.Text + "' and b.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "ItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupplierCode", "Supplier Code", "c.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT b.ItemCode,c.ItemName,a.SupplierCode,c.CustomerPartNo  from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c where a.LocationCode=b.LocationCode  and  A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and b.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupplierCode", "Supplier Code", "c.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT b.ItemCode,c.ItemName,a.SupplierCode,c.CustomerPartNo  from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c where a.LocationCode=b.LocationCode  and  A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.SupplierCode='" + TxtSuppCode.Text + "' and b.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupplierCode", "Supplier Code", "c.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwSchVsGrnPend a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

        //                }

        //                break;

        //            case "PoNo":

        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,A.PoDate from Tbl_SupplierScheduleHd A where  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and a.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,A.PoDate from Tbl_SupplierScheduleHd A where A.LocationCode='" + TxtLocCode.Text + "'and A.SupplierCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and a.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,A.PoDate from Tbl_SupplierScheduleHd A,ViwSupPoAmd b where a.SupplierCode=b.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and A.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,A.PoDate from Tbl_SupplierScheduleHd A,ViwSupPoAmd b where a.SupplierCode=b.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and A.SupplierCode='" + TxtSuppCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and a.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.PoNo,b.PoDate from ViwSchVsGrnPend a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "PoNo", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }

        //                break;

        //            case "SupplierCode":
        //                if (CmbType.Text == "Summary")
        //                {

        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupplierCode,B.PartyName from Tbl_SupplierScheduleHd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupplierCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupplierCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupplierCode,B.PartyName from Tbl_SupplierScheduleHd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupplierCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupplierCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupplierCode,B.PartyName from Tbl_SupplierScheduleHd A,Tbl_VendorHd B,Tbl_POSupplierHd c ,ViwSupPoAmd D where A.SupplierCode=B.PartyCode and c.SupCode=d.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and D.ItemCode='" + TxtItemCode.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupplierCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupplierCode,B.PartyName from Tbl_SupplierScheduleHd A,Tbl_VendorHd B,Tbl_POSupplierHd c ,ViwSupPoAmd D where A.SupplierCode=B.PartyCode and c.SupCode=d.SupCode and A.SupplierCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and D.ItemCode='" + TxtItemCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupplierCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.SupCode,b.PartyName from ViwSchVsGrnPend a,Tbl_VendorHd b,Tbl_POSupplierHd c where a.SupCode=b.PartyCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "SupplierCode", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
        //                break;

        //            case "ScheduleNo":
        //                if (CmbType.Text == "Summary")
        //                {

        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.ScheduleNo,A.ScheduleDate from Tbl_SupplierScheduleHd A where A.LocationCode='" + TxtLocCode.Text + "' and A.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ScheduleNo", "A.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.ScheduleNo,A.ScheduleDate from Tbl_SupplierScheduleHd A where  A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "ScheduleNo", "A.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.ScheduleNo,A.ScheduleDate from Tbl_SupplierScheduleHd A,ViwSupscheduleAmdNew B where a.LocationCode=b.LocationCode  and  A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and  A.LocationCode='" + TxtLocCode.Text + "'and B.ItemCode='" + TxtItemCode.Text + "'and A.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ScheduleNo", "A.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.ScheduleNo,A.ScheduleDate from Tbl_SupplierScheduleHd A,ViwSupscheduleAmdNew B where a.LocationCode=b.LocationCode  and  A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and B.ItemCode='" + TxtItemCode.Text + "' and A.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ScheduleNo", "A.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.ScheduleNo,A.ScheduleDate from ViwSchVsGrnPend a where a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "ScheduleNo", "a.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
        //                break;


        //            case "Location":
        //                SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                break;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                         SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                         break;

                    case "SummaryItemCode":

                         string str1 = "select DISTINCT b.ItemCode,c.ItemName,c.CustomerPartNo from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                       if (TxtSuppName.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                       if (TxtPoNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }
                       if (TxtScheduleNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                       SW.SWComSearch(str1, "SummaryItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummarySupplier":

                        string str2 = "select DISTINCT a.SupplierCode,d.PartyName from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtItemName.Text != "")
                        {
                            str2 = str2 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SummarySupplier", "a.SupplierCode", "d.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummaryPONO":

                        string str3 = "select DISTINCT a.PoNo,a.PODate from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode  and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtItemName.Text != "")
                        {
                            str3 = str3 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtSuppName.Text != "")
                        {
                            str3 = str3 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "SummaryPONO", "a.PoNo", "a.PODate", this, "where", "Po No", "PO Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummaryScheduleNO":

                        string str4 = "select DISTINCT a.ScheduleNo,a.ScheduleDate from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode  and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtItemName.Text != "")
                        {
                            str4 = str4 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtSuppName.Text != "")
                        {
                            str4 = str4 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }

                        SW.SWComSearch(str4, "SummaryScheduleNO", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "PendingItemCode":

                         string str5 = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwSchVsGrnPend a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                         if (TxtLocCode.Text != "")
                            {
                            str5 = str5 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                           if (TxtScheduleNo.Text != "")
                            {
                                str5 = str5 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str5 = str5 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                            }

                            if (TxtPoNo.Text != "")
                            {
                                str5 = str5 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                            }

                            SW.SWComSearch(str5, "PendingItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "PendingSupplier":
                        string str6 = "Select distinct a.SupCode,b.PartyName from ViwSchVsGrnPend a,Tbl_VendorHd b,Tbl_POSupplierHd c where a.SupCode=b.PartyCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                          if (TxtLocCode.Text != "")
                          {
                              str6 = str6 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                          }
                         if (TxtPoNo.Text != "")
                         {
                             str6 = str6 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                          }

                         if (TxtItemCode.Text != "")
                           {
                               str6 = str6 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                         if (TxtScheduleNo.Text != "")
                         {
                             str6 = str6 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                         }

                         SW.SWComSearch(str6, "PendingSupplier", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                     break;

                    case "PendingPONO":
                     string str7 = "Select distinct a.PoNo,b.PoDate from ViwSchVsGrnPend a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                    if (TxtLocCode.Text != "")
                     {
                         str7 = str7 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                     }
                    if (TxtSuppCode.Text != "")
                     {
                        str7 = str7 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                     }

                     if (TxtItemCode.Text != "")
                      {
                         str7 = str7 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                       {
                          str7 = str7 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                       }

                      SW.SWComSearch(str7, "PendingPONO", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;

                    case "PendingScheduleNO":
                      string str8 = "Select distinct a.ScheduleNo,A.ScheduleDate from ViwSchVsGrnPend a where a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                    if (TxtLocCode.Text != "")
                         {
                             str8 = str8 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                         }
                    if (TxtPoNo.Text != "")
                         {
                             str8 = str8 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                         }

                     if (TxtItemCode.Text != "")
                         {
                             str8 = str8 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                         }
                     if (TxtSuppCode.Text != "")
                     {
                         str8 = str8 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                     }
                     SW.SWComSearch(str8, "PendingScheduleNO", "a.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;

                    case "SCSummaryItemCode":

                      string str9 = "select DISTINCT b.PartNo AS ItemCode,c.ItemName from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                      if (TxtSuppName.Text != "")
                      {
                          str9 = str9 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                      }
                      if (TxtPoNo.Text != "")
                      {
                          str9 = str9 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                      {
                          str9 = str9 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                      }

                      SW.SWComSearch(str9, "SCSummaryItemCode", "b.PartNo", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                      break;

                    case "SCSummarySupplier":

                      string str10 = "select DISTINCT a.SubContractCode,d.PartyName from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                      if (TxtItemName.Text != "")
                      {
                          str10 = str10 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                      }
                      if (TxtPoNo.Text != "")
                      {
                          str10 = str10 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                      {
                          str10 = str10 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                      }

                      SW.SWComSearch(str10, "SCSummarySupplier", "a.SubContractCode", "d.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                      break;

                    case "SCSummaryPONO":

                      string str11 = "select DISTINCT a.PoNo,a.PODate from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and  a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                      if (TxtItemName.Text != "")
                      {
                          str11 = str11 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                      }
                      if (TxtSuppName.Text != "")
                      {
                          str11 = str11 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                      {
                          str11 = str11 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                      }

                      SW.SWComSearch(str11, "SCSummaryPONO", "a.PoNo", "a.PODate", this, "where", "Po No", "PO Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                      break;

                    case "SCScheduleNO":

                      string str12 = "select DISTINCT a.ScheduleNo,a.ScheduleDate from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                      if (TxtItemName.Text != "")
                      {
                          str12 = str12 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                      }
                      if (TxtSuppName.Text != "")
                      {
                          str12 = str12 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                      }
                      if (TxtPoNo.Text != "")
                      {
                          str12 = str12 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                      }

                      SW.SWComSearch(str12, "SCScheduleNO", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                      break;

                    case "SCPendingItemCode":

                      string str13 = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwSCSchVsGrnPend a,ViwSCPOAMD b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                      if (TxtLocCode.Text != "")
                      {
                          str13 = str13 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                      {
                          str13 = str13 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                      }
                      if (TxtSuppCode.Text != "")
                      {
                          str13 = str13 + " " + "and" + " " + "a.SubContractCode=" + "'" + TxtSuppCode.Text + "'";
                      }

                      if (TxtPoNo.Text != "")
                      {
                          str13 = str13 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                      }

                      SW.SWComSearch(str13, "SCPendingItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                      break;

                    case "SCPendingSupplier":
                      string str14 = "Select distinct a.SubContractCode,b.PartyName from ViwSCSchVsGrnPend a,Tbl_VendorHd b,Tbl_SCPOHd c where a.SubContractCode=b.PartyCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                      if (TxtLocCode.Text != "")
                      {
                          str14 = str14 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                      }
                      if (TxtPoNo.Text != "")
                      {
                          str14 = str14 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                      }

                      if (TxtItemCode.Text != "")
                      {
                          str14 = str14 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                      {
                          str14 = str14 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                      }

                      SW.SWComSearch(str14, "SCPendingSupplier", "a.SubContractCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;

                    case "SCPendingPONO":
                      string str15 = "Select distinct a.PoNo,b.PODt from ViwSCSchVsGrnPend a,ViwSCPOAMD b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                      if (TxtLocCode.Text != "")
                      {
                          str15 = str15 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                      }
                      if (TxtSuppCode.Text != "")
                      {
                          str15 = str15 + " " + "and" + " " + "a.SubContractCode=" + "'" + TxtSuppCode.Text + "'";
                      }

                      if (TxtItemCode.Text != "")
                      {
                          str15 = str15 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                      {
                          str15 = str15 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                      }

                      SW.SWComSearch(str15, "SCPendingPONO", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;

                    case "SCPendingScheduleNO":
                      string str16 = "Select distinct a.ScheduleNo,A.ScheduleDate from ViwSCSchVsGrnPend a where a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                      if (TxtLocCode.Text != "")
                      {
                          str16 = str16 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                      }
                      if (TxtPoNo.Text != "")
                      {
                          str16 = str16 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                      }

                      if (TxtItemCode.Text != "")
                      {
                          str16 = str16 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                      }
                      if (TxtSuppCode.Text != "")
                      {
                          str16 = str16 + " " + "and" + " " + "a.SubContractCode=" + "'" + TxtSuppCode.Text + "'";
                      }
                      SW.SWComSearch(str16, "SCPendingScheduleNO", "a.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "SummaryItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "PendingItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SummaryPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "PendingPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SummarySupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "PendingSupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SummaryScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                    case "PendingScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                    case "SCSummaryItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SCPendingItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SCSummaryPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SCPendingPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SCSummarySupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "SCPendingSupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;


                    case "SCScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                    case "SCPendingScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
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

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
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


        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    FrmV.Show(this);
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
        
        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {

                DataSet ds = new DataSet();


                GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPOFlx.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
                GrdPOFlx.Tree.Column = 0;
                GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdPOFlx.Cols - 1, true);

                if (TxtLocCode.Text != "")
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                    if (CmbType.Text == "Summary")
                    {

                        Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty = 0.00;
                        Double OrdValue = 0.00, RecValue = 0.00, PenValue = 0.00;
                        Double PerFormance = 0.00, ReceivedQty = 0.00,Rate = 0.00;
                        ds = BL.SelectSchVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, TxtScheduleNo.Text, "Summary", TxtFrom.Text, TxtTo.Text);
                        //GrdPOFlx.Rows = 0;
                        if (ds.Tables[0].Rows.Count > 0)
                        {
                            //for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                            //{
                            GrdPOFlx.Rows = 1;
                            GrdPOFlx.Cols = 19;
                            //GrdPOFlx.FrozenCols = 2;
                            GrdPOFlx[0, 0] = "PO No";
                            GrdPOFlx[0, 1] = "Supplier Code";
                            GrdPOFlx[0, 2] = "Supplier Name";
                            GrdPOFlx[0, 3] = "Schedule No";
                            GrdPOFlx[0, 4] = "Schedule Month";
                            GrdPOFlx[0, 5] = "Schedule Date";
                            GrdPOFlx[0, 6] = "Item Code";
                            GrdPOFlx[0, 7] = "Customer Part No";
                            GrdPOFlx[0, 8] = "Item Name";
                            GrdPOFlx[0, 9] = "Rate";
                            GrdPOFlx[0, 10] = "Order Qty";
                            GrdPOFlx[0, 11] = "Order Value";
                            GrdPOFlx[0, 12] = "Received Qty";
                            GrdPOFlx[0, 13] = "Received Value";
                            GrdPOFlx[0, 14] = "Pending Qty";
                            GrdPOFlx[0, 15] = "Pending Value";
                            GrdPOFlx[0, 16] = "pono";
                            GrdPOFlx[0, 17] = "UOM";
                            GrdPOFlx[0, 18] = "PerFormance";
                            GrdPOFlx.OutlineCol = 0;
                            GrdPOFlx.set_ColWidth(0, 220);
                            int i = 0;
                            //GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);




                            for (int j = 1; j < ds.Tables[1].Rows.Count + 1; j++)
                            {
                                //if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                //{
                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                                // GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[j, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();

                                GrdPOFlx[j, 1] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                                GrdPOFlx[j, 2] = ds.Tables[0].Rows[i]["SupName"].ToString();
                                GrdPOFlx[j, 3] = ds.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                GrdPOFlx[j, 4] = ds.Tables[0].Rows[i]["ScheduleMonth"].ToString();
                                GrdPOFlx[j, 5] = Convert.ToDateTime(ds.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");

                                GrdPOFlx[j, 6] = ds.Tables[1].Rows[i]["ItemCode"].ToString();
                                GrdPOFlx[j, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[i]["ItemCode"].ToString());
                                GrdPOFlx[j, 8] = ds.Tables[1].Rows[i]["ItemName"].ToString();
                                GrdPOFlx[j, 9] = ds.Tables[1].Rows[i]["Rate"].ToString();
                                GrdPOFlx[j, 10] = ds.Tables[1].Rows[i]["OrderQty"].ToString();
                                GrdPOFlx[j, 11] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["OrderValue"].ToString()), 2);
                                GrdPOFlx[j, 12] = ds.Tables[1].Rows[i]["ReceivedQty"].ToString();
                                GrdPOFlx[j, 13] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedValue"].ToString()),2);
                                GrdPOFlx[j, 14] = ds.Tables[1].Rows[i]["PendingQty"].ToString();
                                GrdPOFlx[j, 15] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["PendingValue"].ToString()), 2);
                                GrdPOFlx[j, 16] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                GrdPOFlx[j, 17] = ds.Tables[0].Rows[i]["PurchaseUom"].ToString();
                                GrdPOFlx[j, 18] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["PerFormance"].ToString()), 0);

                                ordQty = ordQty + Convert.ToDouble(ds.Tables[1].Rows[i]["OrderQty"].ToString());
                                recQty = recQty + Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedQty"].ToString());
                                PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[i]["PendingQty"].ToString());
                                OrdValue = OrdValue + Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["OrderValue"].ToString()), 2);
                                RecValue = RecValue + Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedValue"].ToString()), 2);
                                PenValue = PenValue + Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["PendingValue"].ToString()), 2);
                                
                                i++;
                            }
                          
                            GrdPOFlx.set_ColHidden(16, true);
                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ordQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 11] = OrdValue.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 12] = recQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 13] = RecValue.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 14] = PndQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 15] = PenValue.ToString();
                            PerFormance = Math.Round((recQty / ordQty) * 100,0);
                            GrdPOFlx[GrdPOFlx.Rows - 1, 18] = PerFormance.ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 14] = TotalReceivable.ToString();
                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[i - 1]["OrderQty"].ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[i - 1]["ReceivedQty"].ToString();
                            ////GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[2].Rows[0]["ConversionQty"].ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[i - 1]["PendingQty"].ToString();
                            //GrdPOFlx.Subtotal(AggregateEnum.Sum, 0, 5, 8);

                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                            GrdPOFlx.AutoSizeCols();
                        }

                    }


                    else
                    {

                        GrdPOFlx.Rows = 1;
                        GrdPOFlx.Cols = 12;
                        //GrdPOFlx.FrozenCols = 2;
                        GrdPOFlx[0, 0] = "PO No";
                        GrdPOFlx[0, 1] = "Supplier Code";
                        GrdPOFlx[0, 2] = "Supplier Name";
                        GrdPOFlx[0, 3] = "Schedule No";
                        GrdPOFlx[0, 4] = "Schedule Date";
                        GrdPOFlx[0, 5] = "Item Code";
                        GrdPOFlx[0, 6] = "Customer Part No";
                        GrdPOFlx[0, 7] = "Item Name";
                        GrdPOFlx[0, 8] = "Order Qty";
                        GrdPOFlx[0, 9] = "Received Qty";
                        GrdPOFlx[0, 10] = "Pending Qty";
                        GrdPOFlx[0, 11] = "pono";


                        //GrdPOFlx.set_ColHidden(12, false);
                        GrdPOFlx.OutlineCol = 0;
                        GrdPOFlx.set_ColWidth(0, 220);
                        Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty = 0.00;
                        ds = BL.SelectSchVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, TxtScheduleNo.Text, "Pending", TxtFrom.Text, TxtTo.Text);
                        //GrdPOFlx.Rows = 1;
                        if (ds.Tables[0].Rows.Count > 0)
                        {
                            int i = 0;
                            //GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);




                            for (int j = 1; j < ds.Tables[1].Rows.Count + 1; j++)
                            {
                                //if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                //{
                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                                // GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[j, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();

                                GrdPOFlx[j, 1] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                                GrdPOFlx[j, 2] = ds.Tables[0].Rows[i]["SupName"].ToString();
                                GrdPOFlx[j, 3] = ds.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                GrdPOFlx[j, 4] = Convert.ToDateTime(ds.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");

                                GrdPOFlx[j, 5] = ds.Tables[1].Rows[i]["ItemCode"].ToString();
                                GrdPOFlx[j, 6] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[i]["ItemCode"].ToString());
                                GrdPOFlx[j, 7] = ds.Tables[1].Rows[i]["ItemName"].ToString();
                                GrdPOFlx[j, 8] = ds.Tables[1].Rows[i]["OrderQty"].ToString();
                                GrdPOFlx[j, 9] = ds.Tables[1].Rows[i]["ReceivedQty"].ToString();

                                GrdPOFlx[j, 10] = ds.Tables[1].Rows[i]["PendingQty"].ToString();
                                GrdPOFlx[j, 11] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                ordQty = ordQty + Convert.ToDouble(ds.Tables[1].Rows[i]["OrderQty"].ToString());
                                recQty = recQty + Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedQty"].ToString());
                                PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[i]["PendingQty"].ToString());
                                i++;
                            }

                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ordQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 9] = recQty.ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = CONQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 10] = PndQty.ToString();

                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                            GrdPOFlx.AutoSizeCols();
                        }

                    }

                }
            
                }



            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

                
        }


        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
           try
               {

                   if (TxtLocCode.Text == "")
                   {
                       MessageBox.Show("Select The Location Code", SW.strCompanyName);
                       TxtLocCode.Focus();
                   }
                   else
                   {
                       //if (CmbGeneralType.Text == "Supplier")
                       //{
                           if (CmbType.Text == "Summary")
                           {
                               Callsearch("SummaryItemCode");
                           }

                           else if (CmbType.Text == "Pending")
                           {
                               Callsearch("PendingItemCode");
                           }
                           
                       //}
                       //else
                       //{
                           
                       //    if (CmbType.Text == "Summary")
                       //    {
                       //        Callsearch("SCSummaryItemCode");
                       //    }

                       //    else if (CmbType.Text == "Pending")
                       //    {
                       //        Callsearch("SCPendingItemCode");
                       //    }
                       //}

                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                       FrmV.Show(this);
                   }
            
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {

                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryItemCode");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingItemCode");
                        }
                        
                    //}
                    //else
                    //{
                    //    if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCSummaryItemCode");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingItemCode");
                    //    }
                    //}

                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                   
                   if (TxtLocCode.Text == "")
                   {
                       MessageBox.Show("Select The Location Code", SW.strCompanyName);
                       TxtLocCode.Focus();
                   }
                   else
                   {
                       //if (CmbGeneralType.Text == "Supplier")
                       //{
                           if (CmbType.Text == "Summary")
                           {
                               Callsearch("SummaryItemCode");
                           }

                           else if (CmbType.Text == "Pending")
                           {
                               Callsearch("PendingItemCode");
                           }
                       //}
                       //else
                       //{
                       //    if (CmbType.Text == "Summary")
                       //    {
                       //        Callsearch("SCSummaryItemCode");
                       //    }

                       //    else if (CmbType.Text == "Pending")
                       //    {
                       //        Callsearch("SCPendingItemCode");
                       //    }
                       //}

                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                       FrmV.Show(this);
                   }
            
                }
                      else
                        {
                            MessageBox.Show("Select The Type", SW.strCompanyName);
                        }
                   
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtInspNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtInspNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
           try
               {

                   if (TxtLocCode.Text == "")
                   {
                       MessageBox.Show("Select The Location Code", SW.strCompanyName);
                       TxtLocCode.Focus();
                   }
                      
                   else
                   {
                       //if (CmbGeneralType.Text == "Supplier")
                       //{
                           if (CmbType.Text == "Summary")
                           {
                               Callsearch("SummarySupplier");
                           }

                           else if (CmbType.Text == "Pending")
                           {
                               Callsearch("PendingSupplier");
                           }
                       //}
                       //else
                       //{
                       //    if (CmbType.Text == "Summary")
                       //    {
                       //        Callsearch("SCSummarySupplier");
                       //    }

                       //    else if (CmbType.Text == "Pending")
                       //    {
                       //        Callsearch("SCPendingSupplier");
                       //    }
                       //}
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                       FrmV.Show(this);
                   }
            
           
                    
                }
           
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummarySupplier");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }
                        else if (CmbType.Text == "Pending")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("PendingSupplier");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }
                    //    else
                    //    {
                    //        if (CmbType.Text == "Summary")
                    //        {
                    //            Callsearch("SCSummarySupplier");
                    //        }

                    //        else if (CmbType.Text == "Pending")
                    //        {
                    //            Callsearch("SCPendingSupplier");
                    //        }
                    //    }
                    //}
                    else
                    {
                        MessageBox.Show("Select The Type", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        //if (CmbGeneralType.Text == "Supplier")
                        //{
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummarySupplier");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingSupplier");
                            }

                      //  }
                       
                      //else
                      //{
                      //     if (CmbType.Text == "Summary")
                      //     {
                      //         Callsearch("SCSummarySupplier");
                      //     }

                      //     else if (CmbType.Text == "Pending")
                      //     {
                      //         Callsearch("SCPendingSupplier");
                      //     }
                      // }
                       
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        }


                    }
                
                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            TxtPoNo.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSuppCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtScheduleNo.Clear();
            GrdPOFlx.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
            CmbType.SelectedIndex = 0;
            
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    FrmV.Show(this);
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                 GrdPOFlx.Rows = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

       
        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdPOFlx.Rows = 1;
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                 GrdPOFlx.Rows = 1;
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    
                    GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
             
        }



        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryPONO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingPONO");
                        }
                    //}
                    //else
                    //{
                    //     if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCSummaryPONO");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingPONO");
                    //    }
                    //}
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        FrmV.Show(this);
                    }



                }
           
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummaryPONO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtPoNo.Clear();
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("PendingPONO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtPoNo.Clear();
                        }
                      
                        
                    //}
                    //else
                    //{
                    //     if (CmbType.Text == "Summary")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("SCSummaryPONO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);

                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtPoNo.Clear();
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("SCPendingPONO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);

                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtPoNo.Clear();
                    //    }
                      
                    //}
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        //if (CmbGeneralType.Text == "Supplier")
                        //{
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummaryPONO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingPONO");
                            }
                        //}

                        //else
                        //{
                        //    if (CmbType.Text == "Summary")
                        //    {
                        //        Callsearch("SCSummaryPONO");
                        //    }

                        //    else if (CmbType.Text == "Pending")
                        //    {
                        //        Callsearch("SCPendingPONO");
                        //    }
                        //}

                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        }

                    }
                    TxtPoNo.Clear();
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
                 GrdPOFlx.Rows = 1;
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtPoNo.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSuppCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtScheduleNo.Clear();
            GrdPOFlx.Rows = 1;
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {
            
            if (GrdPOFlx.RowSel > 0)
            {
                DataTable DS = new DataTable();

                int Row = GrdPOFlx.RowSel;
                int Col = GrdPOFlx.ColSel;
                if (GrdPOFlx.ColSel == 9)
                {
                    if (Convert.ToString(GrdPOFlx[Row, 9]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            DS = BL.SupGrnSelect("FillPopup1", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 11]), Convert.ToString(GrdPOFlx[Row, 5]), Convert.ToString(GrdPOFlx[Row, 3]), "", "", "");

                            //GrdPopup.Rows = 1;
                            if (DS.Rows.Count > 0)
                            {
                                GrdPopup.Rows = 1;
                                GrdPopup.Cols = 6;
                                //GrdPOFlx.FrozenCols = 2;
                                GrdPopup[0, 0] = "Sl No";
                                GrdPopup[0, 1] = "GRN No";
                                GrdPopup[0, 2] = "GRN Date";
                                GrdPopup[0, 3] = "Schedule No";
                                GrdPopup[0, 4] = "Schedule Date";
                                GrdPopup[0, 5] = "Quantity";
                               

                                for (int i = 0; i < DS.Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1; 
                                    GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["SchlNo"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 4] = Convert.ToDateTime(DS.Rows[i]["SchDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPopup[GrdPopup.Rows - 1, 5] = DS.Rows[i]["ReceivedQty"].ToString();
                                    GrdPopup.AutoSizeCols();
                                }
                                SW.SWRowHeaderNocomp(GrdPopup);
                            }
                        }
                        PnlPopup.BringToFront();
                    }
                }
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {

            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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
                SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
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
                LblSDate.Visible = false;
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

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
              try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryScheduleNO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingScheduleNO");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        FrmV.Show(this);

                    //}
                    //else
                    //{
                    //    if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCScheduleNO");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingScheduleNO");
                    //    }
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //    FrmV.Show(this);
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummaryScheduleNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }
                        else if (CmbType.Text == "Pending")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("PendingScheduleNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }

                    //}
                    //else
                    //{
                    //      if (CmbType.Text == "Summary")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("SummaryScheduleNO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);
                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtSuppCode.Clear();
                    //        TxtSuppName.Clear();
                    //    }
                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("PendingScheduleNO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);
                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtSuppCode.Clear();
                    //        TxtSuppName.Clear();
                    //    }

                   
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                    //    if (CmbGeneralType.Text == "Supplier")
                    //    {
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummaryScheduleNO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingScheduleNO");
                            }
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    //    else
                    //    {
                    //        if (CmbType.Text == "Summary")
                    //        {
                    //            Callsearch("SummaryScheduleNO");
                    //        }

                    //        else if (CmbType.Text == "Pending")
                    //        {
                    //            Callsearch("PendingScheduleNO");
                    //        }
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //        FrmV.Show(this);
                    //        e.Handled = true;
                    //    }

                    //}
                }
                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        //if (CmbGeneralType.Text == "Supplier")
                        //{
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummaryPONO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingPONO");
                            }

                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        //}
                        //else
                        //{
                        //    if (CmbType.Text == "Summary")
                        //    {
                        //        Callsearch("SCSummaryPONO");
                        //    }

                        //    else if (CmbType.Text == "Pending")
                        //    {
                        //        Callsearch("SCPendingPONO");
                        //    }

                        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        //    FrmV.Show(this);
                        //    e.Handled = true;
                        //}


                    }
                    TxtPoNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                //if (CmbGeneralType.Text == "")
                //{
                //    MessageBox.Show("Select The Type", SW.strCompanyName);
                //    TxtLocCode.Focus();
                //    return;
                //}
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter_1(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown_1(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    //if (CmbGeneralType.Text == "")
                    //{
                    //    MessageBox.Show("Select The Type", SW.strCompanyName);
                    //    TxtLocCode.Focus();
                    //    return;
                    //}
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    FrmV.Show(this);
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

        private void TxtLocCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (CmbGeneralType.Text == "")
                    //{
                    //    MessageBox.Show("Select The Type", SW.strCompanyName);
                    //    TxtLocCode.Focus();
                    //    return;
                    //}
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave_1(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                GrdPOFlx.Rows = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryScheduleNO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingScheduleNO");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        FrmV.Show(this);

                    //}
                    //else
                    //{
                    //    if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCScheduleNO");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingScheduleNO");
                    //    }
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //    FrmV.Show(this);
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummaryScheduleNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }
                        else if (CmbType.Text == "Pending")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("PendingScheduleNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                            TxtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }

                //    }
                //    else
                //    {
                //        if (CmbType.Text == "Summary")
                //        {
                //            int keyCode = (int)Keys.F1;
                //            if ((int)e.KeyCode == keyCode)
                //            {
                //                Callsearch("SummaryScheduleNO");
                //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                //                FrmV.Show(this);
                //            }
                //            else
                //            {
                //                e.SuppressKeyPress = false;
                //                e.Handled = true;
                //            }

                //            e.Handled = true;
                //            TxtSuppCode.Clear();
                //            TxtSuppName.Clear();
                //        }
                //        else if (CmbType.Text == "Pending")
                //        {
                //            int keyCode = (int)Keys.F1;
                //            if ((int)e.KeyCode == keyCode)
                //            {
                //                Callsearch("PendingScheduleNO");
                //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                //                FrmV.Show(this);
                //            }
                //            else
                //            {
                //                e.SuppressKeyPress = false;
                //                e.Handled = true;
                //            }

                //            e.Handled = true;
                //            TxtSuppCode.Clear();
                //            TxtSuppName.Clear();
                //        }


                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        //if (CmbGeneralType.Text == "Supplier")
                        //{
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummaryScheduleNO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingScheduleNO");
                            }
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        //}
                        //else
                        //{
                        //    if (CmbType.Text == "Summary")
                        //    {
                        //        Callsearch("SummaryScheduleNO");
                        //    }

                        //    else if (CmbType.Text == "Pending")
                        //    {
                        //        Callsearch("PendingScheduleNO");
                        //    }
                        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        //    FrmV.Show(this);
                        //    e.Handled = true;
                        //}

                    }
                }
                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DockChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click_1(object sender, EventArgs e)
        {

            TxtPoNo.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSuppCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtScheduleNo.Clear();
            GrdPOFlx.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
            CmbType.SelectedIndex = 0;
            CmbGeneralType.SelectedIndex = 0;
            
        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }
        }

        private void GrdPOFlx_KeyDown_1(object sender, KeyEventArgs e)
        {
            //if (CmbGeneralType.Text == "Supplier")
            //{
                if (GrdPOFlx.RowSel > 0)
                {
                    DataTable DS = new DataTable();

                    int Row = GrdPOFlx.RowSel;
                    int Col = GrdPOFlx.ColSel;
                    if (GrdPOFlx.ColSel == 9)
                    {
                        if (Convert.ToString(GrdPOFlx[Row, 9]) != "0.00")
                        {
                            if ((int)e.KeyCode == (int)Keys.Enter)
                            {
                                DS = BL.SupGrnSelect("FillPopup1", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 11]), Convert.ToString(GrdPOFlx[Row, 5]), Convert.ToString(GrdPOFlx[Row, 3]), "", "", "");

                                //GrdPopup.Rows = 1;
                                if (DS.Rows.Count > 0)
                                {
                                    GrdPopup.Rows = 1;
                                    GrdPopup.Cols = 6;
                                    //GrdPOFlx.FrozenCols = 2;
                                    GrdPopup[0, 0] = "Sl No";
                                    GrdPopup[0, 1] = "GRN No";
                                    GrdPopup[0, 2] = "GRN Date";
                                    GrdPopup[0, 3] = "Schedule No";
                                    GrdPopup[0, 4] = "Schedule Date";
                                    GrdPopup[0, 5] = "Quantity";


                                    for (int i = 0; i < DS.Rows.Count; i++)
                                    {
                                        GrdPopup.Rows = GrdPopup.Rows + 1;
                                        GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
                                        GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
                                        GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["SchlNo"].ToString();
                                        GrdPopup[GrdPopup.Rows - 1, 4] = Convert.ToDateTime(DS.Rows[i]["SchDate"].ToString()).ToString("dd/MM/yyyy");
                                        GrdPopup[GrdPopup.Rows - 1, 5] = DS.Rows[i]["ReceivedQty"].ToString();
                                        GrdPopup.AutoSizeCols();
                                    }
                                    SW.SWRowHeaderNocomp(GrdPopup);
                                }
                            }
                            PnlPopup.BringToFront();
                        }
                    //}
                }
            }
        }

        private void BtnClose_Click_1(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void TxtFrom_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtTo_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void DTP6_ValueChanged_1(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(DTP6.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }
     
    }
}



            
      