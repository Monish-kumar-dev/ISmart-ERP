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
    public partial class FrmPoVsGRNPendDetails : Form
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

        public FrmPoVsGRNPendDetails()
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

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ItemCode":
                        if (CmbType.Text == "Summary")
                        {
                            if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text == "" && TxtCost.Text == ""  )
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text == "" && TxtCost.Text == ""  )
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text != "" && TxtCost.Text == ""  )
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text == "" && TxtCost.Text != ""  )
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.CostCenter='" + TxtCost.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text != "" && TxtCost.Text != ""  )
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.CostCenter='" + TxtCost.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }

 
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text == "" && TxtCost.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'  and A.SupCode='" + TxtSuppCode.Text + "' and A.CostCenter='" + TxtCost.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");    
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text != "" && TxtCost.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.CostCenter='" + TxtCost.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text != "" && TxtCost.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            
                            
                        }
                        else
                        {
                            string str = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwPoVsGrnPend a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and b.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                            if (TxtLocCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                            }

                            if (TxtPoNo.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                            }

                            if (TxtCost.Text != "")
                            {
                                str = str + " " + "and" + " " + "b.CostCenter=" + "'" + TxtCost.Text + "'";
                            }

                            SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                        }

                        break;

                    case "PoNo":

                        if (CmbType.Text == "Summary")
                        {
                            if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "" && TxtCost.Text == ""  )
                            { 
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "" && TxtCost.Text == "" )
                            {
                                  SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "" && TxtCost.Text == ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "" && TxtCost.Text != ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "'  and A.CostCenter='" + TxtCost.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "" && TxtCost.Text != ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where   A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and A.CostCenter='" + TxtCost.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }


                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "" && TxtCost.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "" && TxtCost.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and A.CostCenter='" + TxtCost.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "" && TxtCost.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and A.CostCenter='" + TxtCost.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd) and C.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            
                        }
                        else
                        {
                            string str = "Select distinct a.PoNo,b.PoDate from ViwPoVsGrnPend a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and b.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                            if (TxtLocCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                            }

                            if (TxtItemCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }

                            if (TxtCost.Text != "")
                            {
                                str = str + " " + "and" + " " + "b.CostCenter=" + "'" + TxtCost.Text + "'";
                            }

                            SW.SWComSearch(str, "PoNo", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }

                        break;

                    case "SupplierCode":
                        if (CmbType.Text == "Summary")
                        {

                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "" && TxtSuppCode.Text == ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "" && TxtCost.Text == ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "" && TxtCost.Text == "" )
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "" && TxtCost.Text != ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.CostCenter='" + TxtCost.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "" && TxtCost.Text != "" )
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.ItemCode='" + TxtItemCode.Text + "'and A.CostCenter='" + TxtCost.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }


                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "" && TxtCost.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "'and A.ItemCode='" + TxtItemCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "" && TxtCost.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "'and A.CostCenter='" + TxtCost.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "" && TxtCost.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'and A.CostCenter='" + TxtCost.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                             

                        }
                        else
                        {
                            string str = "Select distinct a.SupCode,b.PartyName from ViwPoVsGrnPend a,Tbl_VendorHd b,Tbl_POSupplierHd c where a.SupCode=b.PartyCode  and a.PendingQty>0  and c.SupCode=b.PartyCode  and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                            if (TxtLocCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtPoNo.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                            }

                            if (TxtItemCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtCost.Text != "")
                            {
                                str = str + " " + "and" + " " + "d.CostCenter=" + "'" + TxtCost.Text + "'";
                            }

                            SW.SWComSearch(str, "SupplierCode", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;



                    case "CostCenterN":
                        if (CmbType.Text == "Summary")
                        {

                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "" && TxtSuppCode.Text == ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text == "" )
                            {
                                SW.SWComSearch("Select DISTINCT A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "" && TxtSuppCode.Text == ""  )
                            {
                                SW.SWComSearch("Select DISTINCT  A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", " ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "" && TxtSuppCode.Text != ""  )
                            {
                                SW.SWComSearch("Select DISTINCT  A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text != ""  )
                            {
                                SW.SWComSearch("Select DISTINCT A.CostCenter  from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.ItemCode='" + TxtItemCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", " ", this, "where", "Cost Center", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }


                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "'and A.ItemCode='" + TxtItemCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT  A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", " ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT  A.CostCenter from ViwSupPoAmd A,Tbl_VendorHd B,Tbl_POSupplierHd c where A.SupCode=B.PartyCode and A.SupCode=c.SupCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "'and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "CostCenterN", "A.CostCenter", "", this, "where", "Cost Center", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                             


                        }
                        else
                        {
                            string str = "Select distinct D.CostCenter  from ViwPoVsGrnPend a,Tbl_VendorHd b,Tbl_POSupplierHd c,ViwSupPoAmd D where a.SupCode=b.PartyCode and c.PoNo=d.PoNo and a.PendingQty>0 and c.PoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                            if (TxtLocCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtPoNo.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                            }

                            if (TxtItemCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                            }

                            SW.SWComSearch(str, "CostCenterN", "d.CostCenter", "", this, "where", "Cost Center", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;



                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "ItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "PoNo":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SupplierCode":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "CostCenterN":
                        TxtCost.Text = FrmView.listvar;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockDetails");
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
                    if (CmbType.Text=="Summary")
                    {

                        GrdPOFlx.Rows = 1;
                        GrdPOFlx.Cols = 19;
                        //GrdPOFlx.FrozenCols = 2;
                        GrdPOFlx[0, 0] = "PO No";
                        GrdPOFlx[0, 1] = "PO Date";
                        GrdPOFlx[0, 2] = "Supplier Code";
                        GrdPOFlx[0, 3] = "Supplier Name";
                        GrdPOFlx[0, 4] = "Item Code";
                        GrdPOFlx[0, 5] = "Customer Part No";
                        GrdPOFlx[0, 6] = "Item Name";
                        GrdPOFlx[0, 7] = "Uom";
                        GrdPOFlx[0, 8] = "PurchaseUom";
                        GrdPOFlx[0, 9] = "Order Qty";
                        GrdPOFlx[0, 10] = "Received Qty";
                        GrdPOFlx[0, 11] = "Conversion Qty";
                        GrdPOFlx[0, 12] = "Pending Qty";
                        GrdPOFlx[0, 13] = "pono";
                        GrdPOFlx[0, 14] = "Bill No";
                        GrdPOFlx[0, 15] = "Bill Date";
                        GrdPOFlx[0, 16] = "DC No";
                        GrdPOFlx[0, 17] = "DC Date";
                        GrdPOFlx[0, 18] = "Rate";

                        GrdPOFlx.OutlineCol = 0;
                        GrdPOFlx.set_ColWidth(0, 220);
                        ds = BL.SelectPoVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, "Summary", TxtFrom.Text, TxtTo.Text);

                    GrdPOFlx.Rows = 1;
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                       // for (int i = 0; i < ds.Tables[0].Rows.Count - 2; i++)
                        {
                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                            GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(ds.Tables[0].Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                            GrdPOFlx[GrdPOFlx.Rows - 1, 2] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 3] = ds.Tables[0].Rows[i]["SupName"].ToString();


                            for (int j = 0; j < ds.Tables[1].Rows.Count; j++)
                            {
                                if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                {
                                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 4] = ds.Tables[1].Rows[j]["ItemCode"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[j]["ItemCode"].ToString());
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = ds.Tables[1].Rows[j]["ItemName"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = ds.Tables[1].Rows[j]["Uom"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[j]["PurchaseUom"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[j]["OrderQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[j]["ReceivedQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = ds.Tables[1].Rows[j]["ConversionQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = ds.Tables[1].Rows[j]["PendingQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 13] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                    //GrdPOFlx[GrdPOFlx.Rows - 1, 14] = ds.Tables[1].Rows[i]["BillNo"].ToString();
                                    //GrdPOFlx[GrdPOFlx.Rows - 1, 15] = ds.Tables[1].Rows[i]["DcNo"].ToString();
                                    //GrdPOFlx[GrdPOFlx.Rows - 1, 16] = ds.Tables[1].Rows[i]["DcDate"].ToString();
                                    String GRNNO = SW.SWGet_Name("GrnNo", "Tbl_GrnSchedule", "PONO", ds.Tables[1].Rows[j]["PoNo"].ToString());
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 14] = SW.SWGet_Name("BillNo", "Tbl_SupGrnHd", "GrnNo", GRNNO);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 15] = SW.SWGet_Name("BillDate", "Tbl_SupGrnHd", "GrnNo", GRNNO);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 16] = SW.SWGet_Name("DcNo", "Tbl_SupGrnHd", "GrnNo", GRNNO);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 17] = SW.SWGet_Name("DcDate", "Tbl_SupGrnHd", "GrnNo", GRNNO);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 18] = SW.SWGet_NameTwo("rate", "Tbl_POSupplierdt", "pono", ds.Tables[0].Rows[i]["PoNo"].ToString(), "itemcode", ds.Tables[1].Rows[j]["ItemCode"].ToString());
                                }
                            }

                        }
                        //GrdPOFlx.set_ColHidden(11, true);
                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                        GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                        GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                        GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[2].Rows[0]["OrderQty"].ToString();
                        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[2].Rows[0]["ReceivedQty"].ToString();
                        GrdPOFlx[GrdPOFlx.Rows - 1, 11] = ds.Tables[2].Rows[0]["ConversionQty"].ToString();
                        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = ds.Tables[2].Rows[0]["PendingQty"].ToString();

                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                        GrdPOFlx.AutoSizeCols();
                    }

                    }
                    else
                    {

                        GrdPOFlx.Rows = 1;
                        GrdPOFlx.Cols = 16;
                        //GrdPOFlx.FrozenCols = 2;
                        GrdPOFlx[0, 0] = "PO No";
                        GrdPOFlx[0, 1] = "PO Date";
                        GrdPOFlx[0, 2] = "Supplier Code";
                        GrdPOFlx[0, 3] = "Supplier Name";
                        GrdPOFlx[0, 4] = "Item Code";
                        GrdPOFlx[0, 5] = "Customer Part No";
                        GrdPOFlx[0, 6] = "Item Name";
                        GrdPOFlx[0, 7] = "Uom";
                        GrdPOFlx[0, 8] = "PurchaseUom";
                        GrdPOFlx[0, 9] = "Order Qty";
                        GrdPOFlx[0, 10] = "Received Qty";
                        GrdPOFlx[0, 11] = "Conversion Qty";
                        GrdPOFlx[0, 12] = "Pending Qty";
                        GrdPOFlx[0, 13] = "Po Type";
                        GrdPOFlx[0, 14] = "Po Status";
                        GrdPOFlx[0, 15] = "Rate";
                       
                        GrdPOFlx.set_ColHidden(14, false);
                        GrdPOFlx.OutlineCol = 0;
                        GrdPOFlx.set_ColWidth(0, 220);
                        Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty=0.00;
                        ds = BL.SelectPoVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, "Pending", TxtFrom.Text, TxtTo.Text);
                    GrdPOFlx.Rows = 1;
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                            GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(ds.Tables[0].Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                            GrdPOFlx[GrdPOFlx.Rows - 1, 2] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 3] = ds.Tables[0].Rows[i]["SupName"].ToString();
                          if(ds.Tables[0].Rows[i]["ChkOpen"].ToString()=="1")
                          {
                              GrdPOFlx[GrdPOFlx.Rows - 1, 11] = "OPEN PO";
                          }
                          else
                          {
                               GrdPOFlx[GrdPOFlx.Rows - 1, 11] ="NORMAL PO";
                          }
                       /* if (ds.Tables[0].Rows[i]["ChkClose"].ToString() == "1")
                          {
                              GrdPOFlx[GrdPOFlx.Rows - 1, 12] = "CLOSED";
                              GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.LightCoral);
                          }

                          GrdPOFlx[GrdPOFlx.Rows - 1, 12] = SW.SWGet_Name("CloseRemarks", "ViwSupPoAmd", "PoNo", ds.Tables[0].Rows[i]["PoNo"].ToString()); */
                         
                            for (int j = 0; j < ds.Tables[1].Rows.Count; j++)
                            {
                                if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                {
                                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 4] = ds.Tables[1].Rows[j]["ItemCode"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = ds.Tables[1].Rows[j]["ItemName"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = ds.Tables[1].Rows[j]["Uom"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[j]["PurchaseUom"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[j]["OrderQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[j]["ReceivedQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = ds.Tables[1].Rows[j]["ConversionQty"].ToString();
                                    if (ds.Tables[0].Rows[i]["ChkOpen"].ToString() == "0")
                                    {
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = ds.Tables[1].Rows[j]["PendingQty"].ToString();
                                    }
                                    else
                                    {
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = "";
                                    }

                                    GrdPOFlx[GrdPOFlx.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[j]["ItemCode"].ToString());
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = ds.Tables[1].Rows[j]["ItemName"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = ds.Tables[1].Rows[j]["Uom"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[j]["PurchaseUom"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[j]["OrderQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[j]["ReceivedQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = ds.Tables[1].Rows[j]["ConversionQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = ds.Tables[1].Rows[j]["PendingQty"].ToString();
                                       ordQty= ordQty +Convert.ToDouble(ds.Tables[1].Rows[j]["OrderQty"].ToString());
                                     recQty= recQty +Convert.ToDouble(ds.Tables[1].Rows[j]["ReceivedQty"].ToString());
                                     CONQty = CONQty + Convert.ToDouble(ds.Tables[1].Rows[j]["ConversionQty"].ToString());
                                     if (ds.Tables[0].Rows[i]["ChkOpen"].ToString() == "0")
                                     {
                                         PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[j]["PendingQty"].ToString());
                                     }

                                     GrdPOFlx[GrdPOFlx.Rows - 1, 13] = ds.Tables[1].Rows[j]["Postatus"].ToString();
                                     GrdPOFlx[GrdPOFlx.Rows - 1, 15] = SW.SWGet_NameTwo("rate", "Tbl_POSupplierdt", "pono", ds.Tables[0].Rows[i]["PoNo"].ToString(), "itemcode", ds.Tables[1].Rows[j]["ItemCode"].ToString());


                                }
                            }


                        }
                    }
                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                        GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                        GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                        GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ordQty.ToString();
                        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = recQty.ToString();
                        GrdPOFlx[GrdPOFlx.Rows - 1, 11] = CONQty.ToString();
                        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = PndQty.ToString();

                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                        GrdPOFlx.AutoSizeCols();
                    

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
                    if (CmbType.Text != "")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                        FrmV.Show(this);
                    }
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
                    if (CmbType.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                    }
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
                        if (CmbType.Text != "")
                        {

                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Select The Type", SW.strCompanyName);
                        }
                    }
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
                    if (CmbType.Text != "")
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                        FrmV.Show(this);
                    }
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
                    if (CmbType.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SupplierCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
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
                        if (CmbType.Text != "")
                        {
                            Callsearch("SupplierCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Select The Type", SW.strCompanyName);
                        }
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
            TxtCost.Clear();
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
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
                    if (CmbType.Text != "")
                    {
                        Callsearch("PoNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                        FrmV.Show(this);
                    }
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
                    if (CmbType.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PoNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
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
                        if (CmbType.Text != "")
                        {
                            Callsearch("PoNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Select The Type", SW.strCompanyName);
                        }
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
            GrdPOFlx.Rows = 1;
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {
            
            if (GrdPOFlx.RowSel > 0)
            {
                DataTable DS = new DataTable();

                int Row = GrdPOFlx.RowSel;
                int Col = GrdPOFlx.ColSel;
                if (GrdPOFlx.ColSel == 8)
                {
                    if (Convert.ToString(GrdPOFlx[Row, 8]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            DS = BL.SupGrnSelect("FillPopup", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 10]), Convert.ToString(GrdPOFlx[Row, 4]), "", "", "", "");

                            //GrdPopup.Rows = 1;
                            if (DS.Rows.Count > 0)
                            {
                                GrdPopup.Rows = 1;
                                GrdPopup.Cols = 4;
                                //GrdPOFlx.FrozenCols = 2;
                                GrdPopup[0, 0] = "Sl No";
                                GrdPopup[0, 1] = "GRN No";
                                GrdPopup[0, 2] = "GRN Date";
                                GrdPopup[0, 3] = "Quantity";

                                for (int i = 0; i < DS.Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1; 
                                    GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["ReceivedQty"].ToString();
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

        

        private void TxtCost_DoubleClick_1(object sender, EventArgs e)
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
                    if (CmbType.Text != "")
                    {
                        Callsearch("CostCenterN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                        FrmV.Show(this);
                    }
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

        private void TxtCost_Enter_1(object sender, EventArgs e)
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

        private void TxtCost_KeyDown_1(object sender, KeyEventArgs e)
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
                    if (CmbType.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("CostCenterN");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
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

        private void TxtCost_KeyPress_1(object sender, KeyPressEventArgs e)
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
                        if (CmbType.Text != "")
                        {
                            Callsearch("CostCenterN");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoVsGrnpend");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Select The Type", SW.strCompanyName);
                        }
                    }
                }
                TxtPoNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCost_Leave_1(object sender, EventArgs e)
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
     
    }
}



            
      