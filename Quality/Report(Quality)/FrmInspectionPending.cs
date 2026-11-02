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
    public partial class FrmInsPending : Form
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

        public FrmInsPending()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtLocName.ForeColor = Color.Gray;
            TxtLocName.Text = "Press F1 For Help";
            this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
            this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
            TxtGRNNo.ForeColor = Color.Gray;
            TxtGRNNo.Text = "Press F1 For Help";
            this.TxtGRNNo.Leave += new System.EventHandler(this.TxtGRNNo_Leave);
            this.TxtGRNNo.Enter += new System.EventHandler(this.TxtGRNNo_Enter);
            TxtName.ForeColor = Color.Gray;
            TxtName.Text = "Press F1 For Help";
            this.TxtName.Leave += new System.EventHandler(this.TxtName_Leave);
            this.TxtName.Enter += new System.EventHandler(this.TxtName_Enter);
            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Help";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
           
        }

        private void Emt()
        {
            if (TxtLocName.Text == "Press F1 For Help")
            {
                TxtLocName.Text = "";
            }
            if (TxtGRNNo.Text == "Press F1 For Help")
            {
                TxtGRNNo.Text = "";
            }
            if (TxtName.Text == "Press F1 For Help")
            {
                TxtName.Text = "";
            }
            if (TxtItemName.Text == "Press F1 For Help")
            {
                TxtItemName.Text = "";
            }
        }

        private void Show()
        {
            if (TxtLocName.Text == "")
            {
                TxtLocName.ForeColor = Color.Gray;
                TxtLocName.Text = "Press F1 For Help";
                this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
                this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
            }
            if (TxtGRNNo.Text == "")
            {
                TxtGRNNo.ForeColor = Color.Gray;
                TxtGRNNo.Text = "Press F1 For Help";
                this.TxtGRNNo.Leave += new System.EventHandler(this.TxtGRNNo_Leave);
                this.TxtGRNNo.Enter += new System.EventHandler(this.TxtGRNNo_Enter);
            }

            if (TxtName.Text == "")
            {
                TxtName.ForeColor = Color.Gray;
                TxtName.Text = "Press F1 For Help";
                this.TxtName.Leave += new System.EventHandler(this.TxtName_Leave);
                this.TxtName.Enter += new System.EventHandler(this.TxtName_Enter);
            }

            if (TxtItemName.Text == "")
            {
                TxtItemName.ForeColor = Color.Gray;
                TxtItemName.Text = "Press F1 For Help";
                this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
                this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "GRNNo":
                        if (CmbType.Text == "Supplier")
                        {

                            if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct GrnNo,GrnDate from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "'", "GRNNo", "GrnNo", "GrnDate", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct GrnNo,GrnDate from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and SupplierCode='" + TxtCode.Text + "'", "GRNNo", "GrnNo", "GrnDate", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct GrnNo,GrnDate from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "GRNNo", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct GrnNo,GrnDate from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and SupplierCode='" + TxtCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "GRNNo", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SCGrnNo,SCGrnDate from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "'", "GRNNo", "SCGrnNo", "SCGrnDate", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SCGrnNo,SCGrnDate from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SubContCode='" + TxtCode.Text + "'", "GRNNo", "SCGrnNo", "SCGrnDate", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SCGrnNo,SCGrnDate from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and RetItemCode='" + TxtItemCode.Text + "'", "GRNNo", "SCGrnNo", "SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SCGrnNo,SCGrnDate from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SubContCode='" + TxtCode.Text + "' and RetItemCode='" + TxtItemCode.Text + "'", "GRNNo", "SCGrnNo", "SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                            
                        break;

                    //case "ItemCode":
                    //    if (CmbType.Text == "Supplier")
                    //    {

                    //        if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct ItemCode,ItemName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct ItemCode,ItemName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and GrnNo='" + TxtGRNNo.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct ItemCode,ItemName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and SupplierCode='" + TxtCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct ItemCode,ItemName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and GrnNo='" + TxtGRNNo.Text + "' and SupplierCode ='" + TxtCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //    }
                    //    else
                    //    {
                    //        if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "RetItemCode", "RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SCGrnNo='" + TxtGRNNo.Text + "'", "ItemCode", "RetItemCode", "RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SubContCode='" + TxtCode.Text + "'", "ItemCode", "RetItemCode", "RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                    //        {
                    //            SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SCGrnNo='" + TxtGRNNo.Text + "' and SubContCode ='" + TxtCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //    }
                     
                    //    break;
                    case "ItemCode":
                        if (CmbType.Text == "Supplier")
                        {

                            if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct a.ItemCode,a.ItemName,b.CustomerPartNo from VIWSUPPGRNPND a,tbl_itemhd b where a.ItemCode=b.ItemCode and isnull(b.Inspection,0)=1 and a.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct a.ItemCode,a.ItemName,b.CustomerPartNo from VIWSUPPGRNPND a,tbl_itemhd b where a.ItemCode=b.ItemCode  and isnull(b.Inspection,0)=1 and a.LocationCode='" + TxtLocCode.Text + "' and a.GrnNo='" + TxtGRNNo.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct a.ItemCode,a.ItemName,b.CustomerPartNo from VIWSUPPGRNPND a,tbl_itemhd b where a.ItemCode=b.ItemCode  and isnull(b.Inspection,0)=1 and a.LocationCode='" + TxtLocCode.Text + "' and a.SupplierCode='" + TxtCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct a.ItemCode,a.ItemName,b.CustomerPartNo from VIWSUPPGRNPND a,tbl_itemhd b where a.ItemCode=b.ItemCode  and isnull(b.Inspection,0)=1 and  a.LocationCode='" + TxtLocCode.Text + "' and a.GrnNo='" + TxtGRNNo.Text + "' and a.SupplierCode ='" + TxtCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "RetItemCode", "RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SCGrnNo='" + TxtGRNNo.Text + "'", "ItemCode", "RetItemCode", "RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SubContCode='" + TxtCode.Text + "'", "ItemCode", "RetItemCode", "RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct RetItemCode,RetItemName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SCGrnNo='" + TxtGRNNo.Text + "' and SubContCode ='" + TxtCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        break;

                    case "Code":
                        if (CmbType.Text == "Supplier")
                        {

                            if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SupplierCode,SupplierName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "'", "Code", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SupplierCode,SupplierName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and GrnNo='" + TxtGRNNo.Text + "'", "Code", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SupplierCode,SupplierName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "Code", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SupplierCode,SupplierName from VIWSUPPGRNPND where LocationCode='" + TxtLocCode.Text + "' and GrnNo='" + TxtGRNNo.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "Code", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SubContCode,SubContName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "'", "Code", "SubContCode", "SubContName", this, "where", "Subcontractor Code", "Subcontractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtItemName.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SubContCode,SubContName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SCGrnNo='" + TxtGRNNo.Text + "'", "Code", "SubContCode", "SubContName", this, "where", "Subcontractor Code", "Subcontractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text == "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SubContCode,SubContName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and RetItemCode='" + TxtItemCode.Text + "'", "Code", "SubContCode", "SubContName", this, "where", "Subcontractor Code", "Subcontractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocName.Text != "Press F1 For Help" && TxtGRNNo.Text != "Press F1 For Help" && TxtItemName.Text != "Press F1 For Help")
                            {
                                SW.SWComSearch("select Distinct SubContCode,SubContName from ViwSCInspPnd where LocationCode='" + TxtLocCode.Text + "' and SCGrnNo='" + TxtGRNNo.Text + "' and RetItemCode='" + TxtItemCode.Text + "'", "Code", "SubContCode", "SubContName", this, "where", "Subcontractor Code", "Subcontractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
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

                    case "GRNNo":
                        TxtGRNNo.Text = FrmView.listvar;
                        break;

                    case "Code":
                        TxtName.Text = FrmView.ListSubVar;
                        TxtCode.Text = FrmView.listvar;
                        break;

               
                        
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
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


        public void LoadReport(string LocationCode)
        {
            try
            {
                if (CmbType.Text == "Supplier")
                {
                    
                    GrdInsPending.Rows.Count = 1;
                    Emt();
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    int j = 0;
                    dt = BL.SelectInsPending(TxtLocCode.Text, TxtGRNNo.Text, TxtItemCode.Text, TxtCode.Text, "BtnProcess");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdInsPending.Rows.Add();
                            GrdInsPending[i, 1] = dt.Rows[i - 1]["GrnNo"].ToString();
                            GrdInsPending[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdInsPending[i, 3] = dt.Rows[i - 1]["SupplierCode"].ToString();
                            GrdInsPending[i, 4] = dt.Rows[i - 1]["SupplierName"].ToString();
                            GrdInsPending[i, 5] = dt.Rows[i - 1]["ItemCode"].ToString();
                            GrdInsPending[i, 6] = dt.Rows[i - 1]["ItemName"].ToString();
                            GrdInsPending[i, 7] = dt.Rows[i - 1]["ReceivedQty"].ToString();
                            GrdInsPending[i, 8] = dt.Rows[i - 1]["QTY"].ToString();
                            j++;

                        }

                        SW.SWRowHeaderNocomp(GrdInsPending);
                      
                    }
                    Show();
                }

                else
                {

                    GrdInsPending.Rows.Count = 1;
                    Emt();
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    int j = 0;
                    dt = BL.SelectInsPending(TxtLocCode.Text, TxtGRNNo.Text, TxtItemCode.Text, TxtCode.Text, "BtnProcess1");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdInsPending.Rows.Add();
                            GrdInsPending[i, 1] = dt.Rows[i - 1]["SCGrnNo"].ToString();
                            GrdInsPending[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["SCGrnDate"]).ToString("dd/MM/yyyy");
                            GrdInsPending[i, 3] = dt.Rows[i - 1]["SubContCode"].ToString();
                            GrdInsPending[i, 4] = dt.Rows[i - 1]["SubContName"].ToString();
                            GrdInsPending[i, 5] = dt.Rows[i - 1]["RetItemCode"].ToString();
                            GrdInsPending[i, 6] = dt.Rows[i - 1]["RetItemName"].ToString();
                            GrdInsPending[i, 7] = dt.Rows[i - 1]["RecQuantity"].ToString();
                            GrdInsPending[i, 8] = dt.Rows[i - 1]["PndQty"].ToString();
                            j++;

                        }

                        SW.SWRowHeaderNocomp(GrdInsPending);
                        Show();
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
            LoadReport(TxtLocCode.Text);
        }

        private void TxtName_DoubleClick_1(object sender, EventArgs e)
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
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("Code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("Code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtName_KeyDown_1(object sender, KeyEventArgs e)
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbType.Text == "Supplier")
                        {
                            Callsearch("Code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("Code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtCode.Clear();
                    TxtName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtName_KeyPress_1(object sender, KeyPressEventArgs e)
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
                        if (CmbType.Text == "Supplier")
                        {
                            Callsearch("Code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("Code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                            FrmV.Show(this);
                        }
                    }
                }
                TxtCode.Clear();
                TxtName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    


        private void button1_Click(object sender, EventArgs e)
        {
            TxtGRNNo.Clear();
            TxtName.Clear();
            TxtCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            GrdRejStock.Rows.Clear();
            GrdInsPending.Rows.Count = 1;
            CmbExport.Text = "Excel";
            TxtLocName.ForeColor = Color.Gray;
            TxtLocName.Text = "Press F1 For Help";
            this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
            this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
            TxtGRNNo.ForeColor = Color.Gray;
            TxtGRNNo.Text = "Press F1 For Help";
            this.TxtGRNNo.Leave += new System.EventHandler(this.TxtGRNNo_Leave);
            this.TxtGRNNo.Enter += new System.EventHandler(this.TxtGRNNo_Enter);
            TxtName.ForeColor = Color.Gray;
            TxtName.Text = "Press F1 For Help";
            this.TxtName.Leave += new System.EventHandler(this.TxtName_Leave);
            this.TxtName.Enter += new System.EventHandler(this.TxtName_Enter);
            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Help";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            CmbType.Text = "Supplier";
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                FrmV.Show(this);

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                    FrmV.Show(this);
                    e.Handled = true;
                }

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
                GrdInsPending.Rows.Count = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtName_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdInsPending.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (CmbExport.Text == "Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    
                    GrdInsPending.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
            }
        }


        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
           
        }

     

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtGRNNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

      

        private void TxtJobCardNo_TextChanged(object sender, EventArgs e)
        {
           
        }

      
        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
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
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        private void TxtMrnNo_KeyDown(object sender, KeyEventArgs e)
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtItemCode.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_KeyPress(object sender, KeyPressEventArgs e)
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
                        Callsearch("MRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtMrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdInsPending.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatRetSum_Activated(object sender, EventArgs e)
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

        private void FrmMatRetSum_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmMatRetSum_Load(object sender, EventArgs e)
        {
            try
            {
                
                SW.SWGridColor(GrdRejStock);
                SW.SWRowHeaderNocomp(GrdInsPending);
                GrdInsPending.Rows.Count = 1;
                CmbExport.Text = "Excel";
                GrdInsPending.Rows.Count = 1;
                TxtLocName.Focus();
                CmbType.Text = "Supplier";
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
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
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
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
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdInsPending.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtName_Enter(object sender, EventArgs e)
        {
            if (TxtName.Text == "Press F1 For Help")
            {
                TxtName.Text = "";
                TxtName.ForeColor = Color.Black;
            }
        }

        private void TxtName_Leave(object sender, EventArgs e)
        {
            if (TxtName.Text.Length == 0)
            {
                TxtName.Text = "Press F1 For Help";
                TxtName.ForeColor = Color.LightGray;
            }
        }

        private void TxtName_KeyDown(object sender, KeyEventArgs e)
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbType.Text == "Supplier")
                        {
                            Callsearch("Code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("Code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtCode.Clear();
                    TxtName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtName_TextChanged_1(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtName.Text != "Press F1 For Help")
            //    {
            //        GrdInsPending.Rows.Count = 1;
            //        CmbExport.Text = "Excel";
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_Enter(object sender, EventArgs e)
        {
            if (TxtLocName.Text == "Press F1 For Help")
            {
                TxtLocName.Text = "";
                TxtLocName.ForeColor = Color.Black;
            }
        }

        private void TxtLocName_Leave(object sender, EventArgs e)
        {
            if (TxtLocName.Text.Length == 0)
            {
                TxtLocName.Text = "Press F1 For Help";
                TxtLocName.ForeColor = Color.LightGray;

            }
        }

        private void TxtLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                TxtLocCode.Clear();
                TxtLocName.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtLocCode.Clear();
                TxtLocName.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtLocName.Text != "Press F1 For Help")
            //    {
            //        GrdInsPending.Rows.Count = 1;
            //        CmbExport.Text = "Excel";
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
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
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            if (TxtItemName.Text == "Press F1 For Help")
            {
                TxtItemName.Text = "";
                TxtItemName.ForeColor = Color.Black;
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            if (TxtItemName.Text.Length == 0)
            {
                TxtItemName.Text = "Press F1 For Help";
                TxtItemName.ForeColor = Color.LightGray;

            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtItemName.Text != "Press F1 For Help")
            //    {
            //        GrdInsPending.Rows.Count = 1;
            //        CmbExport.Text = "Excel";
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtGRNNo_DoubleClick(object sender, EventArgs e)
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
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGRNNo_Enter(object sender, EventArgs e)
        {
            if (TxtGRNNo.Text == "Press F1 For Help")
            {
                TxtGRNNo.Text = "";
                TxtGRNNo.ForeColor = Color.Black;
            }
        }

        private void TxtGRNNo_Leave(object sender, EventArgs e)
        {
            if (TxtGRNNo.Text.Length == 0)
            {
                TxtGRNNo.Text = "Press F1 For Help";
                TxtGRNNo.ForeColor = Color.LightGray;

            }
        }

        private void TxtGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                TxtGRNNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier")
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InsPending");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
                e.Handled = true;
                TxtGRNNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGRNNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtGRNNo.Text != "Press F1 For Help")
            //    {
            //        GrdInsPending.Rows.Count = 1;
            //        CmbExport.Text = "Excel";
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CmbType_TextChanged(object sender, EventArgs e)
        {
            TxtLocName.ForeColor = Color.Gray;
            TxtLocName.Text = "Press F1 For Help";
            this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
            this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
            TxtGRNNo.ForeColor = Color.Gray;
            TxtGRNNo.Text = "Press F1 For Help";
            this.TxtGRNNo.Leave += new System.EventHandler(this.TxtGRNNo_Leave);
            this.TxtGRNNo.Enter += new System.EventHandler(this.TxtGRNNo_Enter);
            TxtName.ForeColor = Color.Gray;
            TxtName.Text = "Press F1 For Help";
            this.TxtName.Leave += new System.EventHandler(this.TxtName_Leave);
            this.TxtName.Enter += new System.EventHandler(this.TxtName_Enter);
            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Help";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            GrdInsPending.Rows.Count = 1;
            if (CmbType.Text == "Subcontractor")
            {
                LblSuppName.Visible = false;
                LblScName.Visible = true;
            }
        }

       
       
    }
}



            
      