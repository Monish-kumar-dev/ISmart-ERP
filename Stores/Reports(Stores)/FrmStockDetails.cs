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
    public partial class 
        FrmStockDetails : Form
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

        public FrmStockDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWFormColor(this);
                //SW.SWLabelColor(this);
                SW.SWGridColor(GrdRejStock);
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                flxGrdRej.Rows.Count = 1;
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
                CmblocationDetails();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "GRNNo":
                        if (CmbReportType.Text == "Rejection Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text == "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "", "GRN No", "GRN No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtInspNo.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtInspNo.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "' and a.InspNo='" + TxtInspNo.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtInspNo.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtInspNo.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "' and a. ItemCode='" + TxtItemCode.Text + "'and a.InspNo='" + TxtInspNo.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtInspNo.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "' and a. InspNo='" + TxtInspNo.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "GRNNo", "a.GRNNo", "a.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtInspNo.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "' and a. ItemCode='" + TxtItemCode.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtInspNo.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.GRNNo,b.GRNDt,a.SuppCode,c.SupplierName from ViwStockDetails a,TBL_SUPPINSPHD b,Tbl_SupGrnHd c where a.GRNNo=b.GRNNo and a.SuppCode=c.SupplierCode and a.LocationCode='" + TxtLocCode.Text + "' and a. ItemCode='" + TxtItemCode.Text + "'and a.InspNo='" + TxtInspNo.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "GRNNo", "a.GRNNo", "b.GRNDt", this, "Where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        break;
                    case "LotNo":
                        if (CmbReportType.Text == "Item Stock Vs LotNo")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and  b.locationcode='" + TxtLocCode.Text + "'", "LotNo", "b.BatchNo ", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "LotNo", "b.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and a.SubGroup='" + TxtSub.Text + "'", "LotNo", "b.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and a.MainGroup='" + TxtMain.Text + "' and a.SubGroup='" + TxtSub.Text + "'", "LotNo", "c.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            //
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "'", "LotNo", "b.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and a.SubGroup='" + TxtSub.Text + "' and b.ItemCode='" + TxtItemCode.Text + "'", "LotNo", "b.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and a.MainGroup='" + TxtMain.Text + "' and b.ItemCode='" + TxtItemCode.Text + "'", "LotNo", "b.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.batchno from viwItemStkLotRpt b,ViwItemDetails a,Tbl_Location c where a.Itemcode=b.ItemCode and b.locationcode=c.LocationCode and b.batchno<>'' and b.ItemQty>0  and b.locationcode='" + TxtLocCode.Text + "' and a.MainGroup='" + TxtMain.Text + "' and a.SubGroup='" + TxtSub.Text + "' and b.ItemCode='" + TxtItemCode.Text + "'", "LotNo", "b.BatchNo", "", this, "where", "Lot No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            //
                        }

                        break;


                    case "ItemCode":
                        if (CmbReportType.Text == "Rejection Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text == "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text == "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'and a.GRNNo='" + TxtGrnNo.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text != "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text == "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.InspNo='" + TxtInspNo.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text != "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.GRNNo='" + TxtGrnNo.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text != "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.SuppCode='" + TxtSuppCode.Text + "'and a.InspNo='" + TxtInspNo.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text == "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.GRNNo='" + TxtGrnNo.Text + "'and a.InspNo='" + TxtInspNo.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text != "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,a.ItemName,b.UOM from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.GRNNo='" + TxtGrnNo.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "' and a.InspNo='" + TxtInspNo.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (CmbReportType.Text == "Item Stock Vs LotNo")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.CustomerPartNo from viwItemStkLotRpt a,ViwItemalldetails b where a.ItemCode=b.ItemCode  and  a.locationcode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.CustomerPartNo from viwItemStkLotRpt a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.CustomerPartNo from viwItemStkLotRpt a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.CustomerPartNo from viwItemStkLotRpt a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }


                        else if (CmbReportType.Text == "FG Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtCustomerPartNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from FGStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                                //  SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtCustomerPartNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from FGStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                                //    SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "' and CustomerPartNo='" + TxtCustomerPartNo.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        }
                        else if (CmbReportType.Text == "PDI Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtCustomerPartNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from PDIStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                                //  SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtCustomerPartNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from PDIStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                                //    SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "' and CustomerPartNo='" + TxtCustomerPartNo.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        }
                        else if (CmbReportType.Text == "Item Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,a.ItemName,b.CustomerPartNo from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode  and  a.locationcode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,a.ItemName,b.CustomerPartNo from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,a.ItemName,b.CustomerPartNo from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,a.ItemName,b.CustomerPartNo from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Over All Stock Location")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from ViwItemTransPnd a,Tbl_ItemHd b  where a.ItemCode =b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from ViwItemTransPnd a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from ViwItemTransPnd a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from ViwItemTransPnd a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Scrap Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.GroupCode='" + TxtMain.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.GroupCode='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }


                        else if (CmbReportType.Text == "Rework Stock")
                        {
                            if (TxtLocCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.PartCode,b.ItemName,b.CustomerPartNo  from  Tbl_ReWorkStock a,ViwItemAllDetails b where a.PartCode =b.ItemCode and LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "CutBit Stock")
                        {
                            if (TxtLocCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.ItemCode,b.ItemName  from  Tbl_CutBitStock a,ViwItemAllDetails b where a.ItemCode =b.ItemCode and LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Return To Party Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select Distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (CmbReportType.Text == "Customer Stock")
                        {
                            string str = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_CustItemStock a,ViwItemAllDetails b,tbl_customerht c where a.ItemCode =b.ItemCode and a.CustCode=c.CustomerCode ";

                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtMain.Text != "")
                            {
                                str = str + "and" + " " + "a.MainGroupCode=" + "'" + TxtMain.Text + "'";
                            }
                            if (TxtSub.Text != "")
                            {
                                str = str + "and" + " " + "a.SubGroupCode=" + "'" + TxtSub.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str = str + "and" + " " + "a.CustCode=" + "'" + TxtSuppCode.Text + "'";
                            }
                            SW.SWComSearch(str, "ItemCode", " a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (CmbReportType.Text == "Subcontractor Stock")
                        { string str="";

                            if (chkDc.Checked == true)
                            {
                                str = "Select Distinct a.ItemCode,a.ItemName,a.custPartNo  From ScStockWithCustPartNo a where 1=1  ";
                            }
                            if(ChkTray.Checked == true)
                            {
                                str = "Select Distinct a.ItemCode,a.ItemName,a.custPartNo  From TrayStock a where 1=1  ";
                            }
                            if (chkDc.Checked == false && ChkTray.Checked == false)
                            {

                                 str = "Select Distinct a.ItemCode,a.ItemName,a.custPartNo  From ScStockWithCustPartNo a where 1=1  ";
                            }
                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }

                            if (TxtSuppCode.Text != "")
                            {
                                str = str + "and" + " " + "a.ScCode=" + "'" + TxtSuppCode.Text + "'";
                            }
                            SW.SWComSearch(str, "ItemCode", " a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.custPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (CmbReportType.Text == "Item Issue Stock")
                        {
                            string str = "Select Distinct a.ItemCode,b.ItemName  From Tbl_ItemIssueStock a,ViwItemDetails b where 1=1 and a.Itemcode=b.ItemCode ";

                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }

                            //if (TxtSuppCode.Text != "")
                            //{
                            //    str = str + "and" + " " + "a.ScCode=" + "'" + TxtSuppCode.Text + "'";
                            //}
                            SW.SWComSearch(str, "ItemCode", " a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }



                        break;

                    case "CustomerPartNo":
                        if (TxtLocCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT CustomerPartNo,ItemName from FGStock where LocationCode='" + TxtLocCode.Text + "'", "CustomerPartNo", "CustomerPartNo", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT CustomerPartNo,ItemName from FGStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "CustomerPartNo", "CustomerPartNo", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if (TxtLocCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT CustomerPartNo,ItemName from PDIStock where LocationCode='" + TxtLocCode.Text + "'", "CustomerPartNo", "CustomerPartNo", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT CustomerPartNo,ItemName from PDIStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "CustomerPartNo", "CustomerPartNo", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "PartStock":
                        if (CmbReportType.Text == "Part Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "")
                            {
                                //SW.SWComSearch("Select distinct a.ItemCode,a.RetItemName,a.custPartNo  from PartStock a where a.LocationCode='" + TxtLocCode.Text + "'", "PartStock", "a.ItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name", "Desc", "a.custPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select distinct  a.itemcode,b.RetItemName ,c.customerpartno  from PartStock as a, Tbl_FlowProcessDt as b ,Tbl_ItemHd  as c where a.ItemCode=b.RetItemCode and c.itemcode=b.itemcode  and a.Quantity > 0 and a.LocationCode='" + TxtLocCode.Text + "'", "PartStock", "a.ItemCode", "b.RetItemName", this, "where", "Item Code", "Item Name", "Desc", "c.customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                        }
                        break;

                    case "MainGroup":
                        if (CmbReportType.Text == "Item Stock" || CmbReportType.Text == "Item Stock Vs LotNo")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from ViwGroupRep a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "")                            
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from ViwGroupRep a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from ViwGroupRep a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.SubGroup='" + TxtSub.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from ViwGroupRep a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.SubGroup='" + TxtSub.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (CmbReportType.Text == "Customer Stock")
                        {
                            string str1 = "select distinct a.MainGroupCode,b.MainGroupName from Tbl_CustItemStock a,Tbl_MainGroup b where a.MainGroupCode =b.MainGroupCode  ";

                            if (TxtLocCode.Text != " ")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtSub.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.SubGroupCode=" + "'" + TxtSub.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.CustCode=" + "'" + TxtSuppCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "MainGroup", " a.MainGroupCode", "b.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }

                        else if (CmbReportType.Text == "Scrap Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select Distinct a.GroupCode,b.MainGroupName from Tbl_ScrapStock a,Tbl_MainGroup b where a.GroupCode=b.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "'", "MainGroup", "a.GroupCode", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select Distinct a.GroupCode,b.MainGroupName from Tbl_ScrapStock a,Tbl_MainGroup b where a.GroupCode=b.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "MainGroup", "a.GroupCode", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select Distinct a.GroupCode,b.MainGroupName from Tbl_ScrapStock a,Tbl_MainGroup b,Tbl_ItemHd c where a.GroupCode=b.MainGroupCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and c.SubGroup='" + TxtSub.Text + "'", "MainGroup", "a.GroupCode", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select Distinct a.GroupCode,b.MainGroupName from Tbl_ScrapStock a,Tbl_MainGroup b,Tbl_ItemHd c where a.GroupCode=b.MainGroupCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and c.SubGroup ='" + TxtSub.Text + "'", "MainGroup", "a.GroupCode", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Return To Party Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "" && TxtSuppCode.Text =="")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.SubGroup ='" + TxtSub.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.PartyCode ='" + TxtSuppCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup ='" + TxtSub.Text + "' and a.PartyCode ='" + TxtSuppCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select Distinct b.MainGroup,c.MainGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.SubGroup ='" + TxtSub.Text + "' and a.PartyCode ='" + TxtSuppCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Over All Stock Location")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.LocationCode='" + TxtLocCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Item Code", "MainGroup Code", "Desc", "c.MainGroupName", "MainGroup Name", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode  and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        break;


                    case "SubGroup":
                        if (CmbReportType.Text == "Item Stock" || CmbReportType.Text == "Item Stock Vs LotNo")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "")
                            {
                                //SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c   where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and  a.LocationCode='" + TxtLocCode.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select DISTINCT a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c   where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and  a.LocationCode='" + TxtLocCode.Text + "'", "SubGroup", "a.SubGroup", "b.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "")
                            {
                                //SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select DISTINCT a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "a.SubGroup", "b.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "")
                            {
                                //SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c  where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.MainGroup='" + TxtMain.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select DISTINCT a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c  where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.MainGroup='" + TxtMain.Text + "'", "SubGroup", "a.SubGroup", "b.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "")
                            {
                                //SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.MainGroup='" + TxtMain.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select DISTINCT a.SubGroup,b.SubGroupName from ViwGroupRep a,Tbl_ItemSubGroup b,Tbl_MainGroup c where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.MainGroup='" + TxtMain.Text + "'", "SubGroup", "a.SubGroup", "b.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Over All Stock Location")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,d.SubGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c,Tbl_ItemSubGroup d  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and  a.LocationCode='" + TxtLocCode.Text + "'", "SubGroup", "b.SubGroup", "d.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,d.SubGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c,Tbl_ItemSubGroup d  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "b.SubGroup", "d.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,d.SubGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c,Tbl_ItemSubGroup d  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "d.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,d.SubGroupName from ViwItemTransPnd a,Tbl_ItemHd b,Tbl_MainGroup c,Tbl_ItemSubGroup d  where a.Itemcode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "d.SubGroupName", this, "where", "SubGroup code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Return To Party Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "" && TxtSuppCode.Text =="")
                            {
                                SW.SWComSearch("select Distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_PartyReturnStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text +"' and b.MainGroup='" + TxtMain.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Scrap Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_ScrapStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_ScrapStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_ScrapStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode  and a.locationcode='" + TxtLocCode.Text + "' and a.GroupCode='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select distinct b.SubGroup,c.SubGroupName from Tbl_ScrapStock a,Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.GroupCode='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (CmbReportType.Text == "Customer Stock")
                        {
                            string str1 = "select distinct a.SubGroupCode,b.SubGroupName from Tbl_CustItemStock a,Tbl_ItemSubGroup b where a.SubGroupCode =b.SubGroupCode  ";

                            if (TxtLocCode.Text != " ")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtMain.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.MainGroupCode=" + "'" + TxtMain.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.CustCode=" + "'" + TxtSuppCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "SubGroup", " a.SubGroupCode", "b.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }

                        break;

                    case "InspNo":
                        if (CmbReportType.Text == "Rejection Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails where LocationCode='" + TxtLocCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails   where LocationCode='" + TxtLocCode.Text + "'and GRNNo='" + TxtGrnNo.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails   where LocationCode='" + TxtLocCode.Text + "' and SuppCode='" + TxtSuppCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails   where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails   where LocationCode='" + TxtLocCode.Text + "' and GRNNo='" + TxtGrnNo.Text + "'and SuppCode='" + TxtSuppCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails   where LocationCode='" + TxtLocCode.Text + "'and SuppCode='" + TxtSuppCode.Text + "'and ItemCode='" + TxtItemCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails   where LocationCode='" + TxtLocCode.Text + "' and GRNNo='" + TxtGrnNo.Text + "'and ItemCode='" + TxtItemCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT InspNo,InspDt,ItemCode,GRNNo,SuppCode,SupplierName from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "' and GRNNo='" + TxtGrnNo.Text + "'and SuppCode='" + TxtSuppCode.Text + "' and ItemCode='" + TxtItemCode.Text + "'", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Asc", "ItemCode", "Item Code", "GRNNo", "GRN No", "SuppCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "SupplierCode":
                        if (CmbReportType.Text == "Rejection Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtInspNo.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails where LocationCode='" + TxtLocCode.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtInspNo.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "' and GRNNo='" + TxtGrnNo.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtInspNo.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "'and InspNo='" + TxtInspNo.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtInspNo.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "'and ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtInspNo.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "' and GRNNo='" + TxtGrnNo.Text + "'and InspNo='" + TxtInspNo.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtInspNo.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "'and InspNo='" + TxtInspNo.Text + "'and ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtInspNo.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "'and GRNNo='" + TxtGrnNo.Text + "'and ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtInspNo.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT SuppCode,SupplierName,InspNo from ViwStockDetails  where LocationCode='" + TxtLocCode.Text + "'and GRNNo='" + TxtGrnNo.Text + "'and InspNo='" + TxtInspNo.Text + "' and  ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "SuppCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "InspNo", "Insp No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Return To Party Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "" && TxtSub.Text =="")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode and a.locationcode='" + TxtLocCode.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and c.MainGroup='" + TxtMain.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and c.SubGroup='" + TxtSub.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and c.MainGroup='" + TxtMain.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and c.SubGroup='" + TxtSub.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and c.MainGroup='" + TxtMain.Text + "' and c.SubGroup='" + TxtSub.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select Distinct a.PartyCode,b.PartyName from Tbl_PartyReturnStock a,Tbl_VendorHd b,Tbl_ItemHd c where a.PartyCode=b.PartyCode and a.ItemCode=c.ItemCode  and a.locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and c.MainGroup='" + TxtMain.Text + "' and c.SubGroup='" + TxtSub.Text + "'", "SupplierCode", "a.PartyCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (CmbReportType.Text == "Customer Stock")
                        {
                            string str1 = "select distinct a.CustCode,b.CustomerName from Tbl_CustItemStock a,tbl_customerht b where a.CustCode =b.CustomerCode  ";

                            if (TxtLocCode.Text != " ")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtMain.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.MainGroupCode=" + "'" + TxtMain.Text + "'";
                            }
                            if (TxtSub.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.SubGroupCode=" + "'" + TxtSub.Text + "'";
                            }
                            SW.SWComSearch(str1, "SupplierCode", " a.CustCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (CmbReportType.Text == "Subcontractor Stock")
                        {
                            string str="";
                            if(ChkTray.Checked == true)
                            {
                                str = "select distinct a.ScCode,a.PartyName from TrayStock a where 1=1";
                            }
                            if(chkDc.Checked == true)
                            {
                                str = "Select Distinct a.ScCode ,a.PartyName from ScStock a where 1=1  ";
                            }
                            if(chkDc.Checked == false && ChkTray.Checked == false)
                            {
                                str = "Select Distinct a.ScCode ,a.PartyName from ScStock a where 1=1  ";
                            }

                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }

                            if (TxtItemCode.Text != "")
                            {
                                str = str + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            SW.SWComSearch(str, "SupplierCode", " a.ScCode", "a.PartyName", this, "where", "Subcontractor Code", "Subcontractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CostCenter":
                        if (CmbReportType.Text == "Rejection Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text == "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text == "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'and a.GRNNo='" + TxtGrnNo.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text != "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text == "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.InspNo='" + TxtInspNo.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text != "" && TxtInspNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.GRNNo='" + TxtGrnNo.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text == "" && TxtSuppCode.Text != "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.SuppCode='" + TxtSuppCode.Text + "'and a.InspNo='" + TxtInspNo.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text == "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.GRNNo='" + TxtGrnNo.Text + "'and a.InspNo='" + TxtInspNo.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtGrnNo.Text != "" && TxtSuppCode.Text != "" && TxtInspNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.CostCenter from ViwStockDetails a,TBL_SUPPINSPHD b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.GRNNo='" + TxtGrnNo.Text + "'and a.SuppCode='" + TxtSuppCode.Text + "' and a.InspNo='" + TxtInspNo.Text + "'", "CostCenter", "a.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "FG Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtCustomerPartNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT CostCenter from FGStock where LocationCode='" + TxtLocCode.Text + "'", "CostCenter", "CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                                //  SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (TxtLocCode.Text == "" && TxtCustomerPartNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT CostCenter from FGStock ", "CostCenter", "CostCenter", "", this, "", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                                //  SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtCustomerPartNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT CostCenter from FGStock where LocationCode='" + TxtLocCode.Text + "'", "CostCenter", "CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                //    SW.SWComSearch("Select DISTINCT ItemCode,ItemName from ViwFGStock where LocationCode='" + TxtLocCode.Text + "' and CustomerPartNo='" + TxtCustomerPartNo.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        }
                        else if (CmbReportType.Text == "Item Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode  and  a.locationcode='" + TxtLocCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemStock a,ViwItemalldetails b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Over All Stock Location")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemTransPnd a,Tbl_ItemHd b  where a.ItemCode =b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemTransPnd a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.CostCenter from ViwItemTransPnd a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT  b.CostCenter from ViwItemTransPnd a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else if (CmbReportType.Text == "Scrap Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select  b.CostCenter from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.GroupCode='" + TxtMain.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select  b.CostCenter from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select  b.CostCenter from Tbl_ScrapStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.GroupCode='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }


                        else if (CmbReportType.Text == "Rework Stock")
                        {
                            if (TxtLocCode.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.CostCenter from  Tbl_ReWorkStock a,ViwItemAllDetails b where a.PartCode =b.ItemCode and LocationCode='" + TxtLocCode.Text + "'", "CostCenter", " b.CostCenter", "", this, "where", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }


                        else if (CmbReportType.Text == "Return To Party Stock")
                        {
                            if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select Distinct b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "" && TxtSuppCode.Text == "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text != "" && TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select b.CostCenter from Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "' and a.PartyCode='" + TxtSuppCode.Text + "'", "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (CmbReportType.Text == "Customer Stock")
                        {
                            string str = "select distinct b.CostCenter from Tbl_CustItemStock a,ViwItemAllDetails b,tbl_customerht c where a.ItemCode =b.ItemCode and a.CustCode=c.CustomerCode ";

                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtMain.Text != "")
                            {
                                str = str + "and" + " " + "a.MainGroupCode=" + "'" + TxtMain.Text + "'";
                            }
                            if (TxtSub.Text != "")
                            {
                                str = str + "and" + " " + "a.SubGroupCode=" + "'" + TxtSub.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str = str + "and" + " " + "a.CustCode=" + "'" + TxtSuppCode.Text + "'";
                            }
                            SW.SWComSearch(str, "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (CmbReportType.Text == "Subcontractor Stock")
                        {
                            string str = "Select Distinct a.CostCenter From ScStockWithCustPartNo a where 1=1";

                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }

                            if (TxtSuppCode.Text != "")
                            {
                                str = str + "and" + " " + "a.ScCode=" + "'" + TxtSuppCode.Text + "'";
                            }
                            SW.SWComSearch(str, "CostCenter", " a.CostCenter", "", this, "where", "Cost Center Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (CmbReportType.Text == "Item Issue Stock")
                        {
                            string str = "Select Distinct b.CostCenter  From Tbl_ItemIssueStock a,ViwItemDetails b where 1=1 and a.Itemcode=b.ItemCode ";

                            if (TxtLocCode.Text != " ")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }

                            //if (TxtSuppCode.Text != "")
                            //{
                            //    str = str + "and" + " " + "a.ScCode=" + "'" + TxtSuppCode.Text + "'";
                            //}
                            SW.SWComSearch(str, "CostCenter", "b.CostCenter", "", this, "where", "Cost Center Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }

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

                    case "CustomerPartNo":
                        TxtCustomerPartNo.Text = FrmView.listvar;
                        break;
                    case "CostCenter":
                        TxtCostCenter.Text = FrmView.listvar;
                        break;
                    case "GRNNo":
                        TxtGrnNo.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "PartStock":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "InspNo":
                        TxtInspNo.Text = FrmView.listvar;
                        break;

                    case "SupplierCode":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "MainGroup":
                        TxtMain.Text = FrmView.listvar;
                        TxtMainName.Text = FrmView.ListSubVar;
                        break;

                    case "SubGroup":
                        TxtSub.Text = FrmView.listvar;
                        TxtSubName.Text = FrmView.ListSubVar;
                        break;
                    case "LotNo":
                        txtLotno.Text = FrmView.listvar;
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
                DialogResult MyAction = MessageBox.Show("Do you want to Exit?",SW.strCompanyName, MessageBoxButtons.YesNo);
                if (MyAction == DialogResult.Yes)
                {
                    button1_Click(1, e);
                    this.Hide();
                }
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
                if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else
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
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockDetails");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubAssemply_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRejStock);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubAssemply_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdRejStock, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                e.SuppressKeyPress = false;
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdRejStock);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdRejStock.Rows.Insert(GrdRejStock.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdRejStock);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxStockArrow.Visible = false;
            flxGrdRej.Visible = true;
            if (CmbReportType.Text == "")
            {
                MessageBox.Show("Select The Report Type", SW.strCompanyName);
                CmbReportType.Focus();
            }
            if (CmbReportType.Text == "Stock Statement")
            {

                if (TxtFrom.Text == "" || TxtTo.Text == "")
                {
                    MessageBox.Show("From & To Date Should Be Must");
                    return;
                }

                DataTable DtLocation = new DataTable();
                DataRow DRows = null;
                DtLocation = new DataTable();
                DtLocation.Columns.Add(new DataColumn("LocationCode", typeof(String)));

                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    if (ChkListMainGroup.GetItemChecked(i))
                    {
                        string str = (string)ChkListMainGroup.Items[i];
                        DRows = DtLocation.NewRow();
                        DRows["LocationCode"] = str;
                        DtLocation.Rows.Add(DRows);
                        dt1 = DtLocation;
                    }
                    else
                    {
                        string str = (string)ChkListMainGroup.Items[i];
                    }
                }


                if (dt1.Rows.Count == 0)
                {
                    MessageBox.Show("Should Be Must Any One Location ", SW.strCompanyName);
                    return;
                }


                dt.Rows.Clear();
                dt = BL.SelectStockStatement(TxtLocCode.Text, "", TxtFrom.Text, TxtTo.Text, "All", dt1);
                //flxGrdRej.DataSource = dt;
                if (dt.Rows.Count > 0)
                {
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 37;

                    for (int k = 1; k <= 19; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    for (int R = 20; R <= 35; R++)
                    {
                        flxGrdRej.Cols[R].Visible = true;
                    }
                    //for (int c = 19; c < (dt.Columns.Count + 19); c++)
                    //{
                    //    flxGrdRej.Cols.Add();
                    //    //flxGrdRej[0, c + 1] = dt.Rows[0][c - 19].ToString();
                    //}
                    flxGrdRej[0, 20] = "Location Code";
                    flxGrdRej[0, 21] = "Item Code";
                    flxGrdRej[0, 22] = "Item Name";
                    flxGrdRej[0, 23] = "Main Group";
                    flxGrdRej[0, 24] = "Sub Group";
                    flxGrdRej[0, 25] = "Uom";
                    flxGrdRej[0, 26] = "QC Pend";
                    flxGrdRej[0, 27] = "Item Stock";
                    flxGrdRej[0, 28] = "FG Stock";
                    flxGrdRej[0, 29] = "SC Stock";
                    flxGrdRej[0, 30] = "Rej To Sup";
                    flxGrdRej[0, 31] = "Wip Stock";
                    flxGrdRej[0, 32] = "Scrap Stock";
                    flxGrdRej[0, 33] = "Rework Stock";
                    flxGrdRej[0, 34] = "Closing Stock";
                    flxGrdRej[0, 35] = "Rate";
                    flxGrdRej[0, 36] = "Stock Value";

                    int j = 0;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        flxGrdRej.Rows.Add();
                        flxGrdRej[i, 20] = dt.Rows[j]["LocationCode"].ToString();
                        flxGrdRej[i, 21] = dt.Rows[j]["ItemCode"].ToString();
                        flxGrdRej[i, 22] = dt.Rows[j]["ItemName"].ToString();
                        flxGrdRej[i, 23] = dt.Rows[j]["MainGroup"].ToString();
                        flxGrdRej[i, 24] = dt.Rows[j]["SubGroup"].ToString();
                        //flxGrdRej[i, 23] = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", dt.Rows[j]["MainGroup"].ToString());
                        //flxGrdRej[i, 24] = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", dt.Rows[j]["SubGroup"].ToString());

                        flxGrdRej[i, 25] = dt.Rows[j]["Uom"].ToString();
                        flxGrdRej[i, 26] = Convert.ToDouble(dt.Rows[j]["QCPnd"]).ToString("F2");
                        flxGrdRej[i, 27] = Convert.ToDouble(dt.Rows[j]["ItemStock"]).ToString("F2");
                        flxGrdRej[i, 28] = Convert.ToDouble(dt.Rows[j]["MainSt"]).ToString("F2");
                        flxGrdRej[i, 29] = Convert.ToDouble(dt.Rows[j]["ScStk"]).ToString("F2");
                        flxGrdRej[i, 30] =Convert.ToDouble( dt.Rows[j]["RejToSup"]).ToString("F2");
                        flxGrdRej[i, 31] = Convert.ToDouble(dt.Rows[j]["WipStk"]).ToString("F2");
                        flxGrdRej[i, 32] =Convert.ToDouble( dt.Rows[j]["ScrapStk"]).ToString("F2");
                        flxGrdRej[i, 33] =Convert.ToDouble( dt.Rows[j]["ReworkStkStk"]).ToString("F2");
                        flxGrdRej[i, 34] = Convert.ToDouble(dt.Rows[j]["ClosingStk"]).ToString("F2");
                        if (dt.Rows[j]["Rate"].ToString() != "")
                        {
                            flxGrdRej[i, 35] = Convert.ToDouble(dt.Rows[j]["Rate"]).ToString("F2");
                        }
                        else
                        {
                            flxGrdRej[i, 35] = 0.00;
                        }
                        if (dt.Rows[j]["StockValue"].ToString() != "")
                        {
                            flxGrdRej[i, 36] = Convert.ToDouble(dt.Rows[j]["StockValue"]).ToString("F2");
                        }
                        else
                        {
                            flxGrdRej[i, 36] = 0.00;
                        }
                        j++;
                    }

                }
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.AutoSizeCols();
                flxGrdRej.Cols[26].Visible = false;
            }
            if (CmbReportType.Text == "Part Stock")
            {
                int j = 0;
                Double s1 = 0;
                dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", "", "", TxtLocCode.Text, "PartStock", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 12;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    //lirow = 9;
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Item Qty";
                    flxGrdRej[0, 10] = "UOM";
                    flxGrdRej[0, 3] = "JobCard No";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    flxGrdRej.Cols[3].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["ItemQty"].ToString();
                            flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            flxGrdRej[i, 3] = dt.Rows[j]["JobCardNo"].ToString();

                            if (dt.Rows[j]["close1"].ToString() == "1")
                            {
                                //C1.Win.C1FlexGrid.CellStyle cs1 = this.flxGrdRej.Styles.Add("test1");
                                //        cs1.BackColor = System.Drawing.Color.Red ;
                                //        this.flxGrdRej.SetCellStyle(i, 3, "test1");

                                C1.Win.C1FlexGrid.CellStyle cc = this.flxGrdRej.Styles.Add("ColumnColor");
                                cc.BackColor = Color.Red;
                                flxGrdRej.Rows[i].Style = cc;


                                s1 += Convert.ToDouble(flxGrdRej[i, 8]);


                            }
                            j++;
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                        flxGrdRej.AutoSizeCols();
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
               
                       
            }

            /// Rework Srock Details

            if (CmbReportType.Text == "Rework Stock")
            {
                if (ChkWithJobcardFG.Checked == false)
                {
                    int j = 0;
                    Double s1 = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", "", "", TxtLocCode.Text, "ReworkStock", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 11;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    //lirow = 9;
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Item Qty";
                    flxGrdRej[0, 10] = "UOM";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["ItemQty"].ToString();
                            flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                        flxGrdRej.AutoSizeCols();
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                }
                else if(ChkWithJobcardFG.Checked == true)
                {
                    int j = 0;
                    Double s1 = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", "", "", TxtLocCode.Text, "ReworkStockJobcard", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 12;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    //lirow = 9;
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "JobCard No";
                    flxGrdRej[0, 9] = "Item Qty";
                    flxGrdRej[0, 11] = "UOM";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    flxGrdRej.Cols[11].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 9] = dt.Rows[j]["ItemQty"].ToString();
                            flxGrdRej[i, 11] = dt.Rows[j]["UOM"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 9]);
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                        flxGrdRej.AutoSizeCols();
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 9] = Convert.ToString(s1);
                }
                
            }
            if (CmbReportType.Text == "Rejection Stock")
            {
                Double s1 = 0;
                    int j = 0;
                    dt = BL.SelectRejectionStock(TxtGrnNo.Text, TxtItemCode.Text, TxtInspNo.Text, TxtSuppCode.Text, "", "", TxtLocCode.Text, "RejLocation", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 10;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }

                    flxGrdRej[0, 1] = "Insp No";
                    flxGrdRej[0, 2] = "Insp Date";
                    flxGrdRej[0, 3] = "GRN No";
                    flxGrdRej[0, 4] = "Supplier Code";
                    flxGrdRej[0, 5] = "Supplier Name";
                    flxGrdRej[0, 6] = "Item Code";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = " Quantity";
                    flxGrdRej[0, 9] = "Reason";

                    flxGrdRej.Cols[1].Visible = true;
                    flxGrdRej.Cols[2].Visible = true;
                    flxGrdRej.Cols[3].Visible = true;
                    flxGrdRej.Cols[4].Visible = true;
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 1] = dt.Rows[j]["InspNo"].ToString();
                            flxGrdRej[i, 2] = Convert.ToDateTime(dt.Rows[j]["InspDt"]).ToString("dd/MM/yyyy");
                            flxGrdRej[i, 3] = dt.Rows[j]["GRNNo"].ToString();
                            flxGrdRej[i, 4] = dt.Rows[j]["SuppCode"].ToString();
                            flxGrdRej[i, 5] = dt.Rows[j]["SupplierName"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["QTY"].ToString();
                            flxGrdRej[i, 9] = dt.Rows[j]["ReasonName"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
            //Item vs LotNo

            if (CmbReportType.Text == "Item Stock Vs LotNo")
            {
                Double ISL = 0;
                if (TxtLocCode.Text != "" && CmbReportType.Text != "")
                {
                    int j = 0;

                    Double s1 = 0;
                    dt = BL.SelectRejectionStock(TxtGrnNo.Text, TxtItemCode.Text, txtLotno.Text, TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "LotNo", "");
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 11;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Item Qty";
                    flxGrdRej[0, 9] = "Lot No";
                    flxGrdRej[0, 10] = "UOM";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = Convert.ToDouble(dt.Rows[j]["ItemQty"]).ToString("F2");
                            ISL = ISL + Convert.ToDouble(dt.Rows[j]["ItemQty"]);
                            flxGrdRej[i, 9] = dt.Rows[j]["batchno"].ToString();
                            flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            //s1 += Convert.ToDouble(flxGrdRej[i, 6]);
                            j++;
                        }
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, flxGrdRej.Cols.Count - 3] = ISL;
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
            }

            //
            if (CmbReportType.Text == "PDI Stock")
            {

                //if (TxtLocCode.Text != "" && CmbReportType.Text != "" && TxtItemCode.Text == "" && TxtCustomerPartNo.Text == "")
                //{
                //    dt = BL.SelectRejectionStock("", "", "", "", "", "", TxtLocCode.Text, "FGStockall", TxtCostCenter.Text);
                //}

                if (ChkWithJobcardFG.Checked == false)
                {
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, TxtCustomerPartNo.Text, "", "", "", TxtLocCode.Text, "PDIStock", TxtCostCenter.Text);


                    int j = 0;
                    Double s1 = 0;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 9;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Item Qty";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["Qty"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
                else if (ChkWithJobcardFG.Checked == true)
                {

                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, TxtCustomerPartNo.Text, "", "", "", TxtLocCode.Text, "PDIStockJobcard", TxtCostCenter.Text);


                    int j = 0;
                    Double s1 = 0;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 10;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Jobcard No";
                    flxGrdRej[0, 9] = "Item Qty";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 9] = dt.Rows[j]["Qty"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 9]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 9] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
            }
            if (CmbReportType.Text == "FG Stock")
            {

                //if (TxtLocCode.Text != "" && CmbReportType.Text != "" && TxtItemCode.Text == "" && TxtCustomerPartNo.Text == "")
                //{
                //    dt = BL.SelectRejectionStock("", "", "", "", "", "", TxtLocCode.Text, "FGStockall", TxtCostCenter.Text);
                //}

                if (ChkWithJobcardFG.Checked == false)
                {
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, TxtCustomerPartNo.Text, "", "", "", TxtLocCode.Text, "FGStock", TxtCostCenter.Text);


                    int j = 0;
                    Double s1 = 0;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 9;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Item Qty";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["Qty"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
                else if (ChkWithJobcardFG.Checked == true)
                {

                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, TxtCustomerPartNo.Text, "", "", "", TxtLocCode.Text, "FGStockJobcard", TxtCostCenter.Text);


                    int j = 0;
                    Double s1 = 0;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 10;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Jobcard No";
                    flxGrdRej[0, 9] = "Item Qty";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 9] = dt.Rows[j]["Qty"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 9]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 9] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
            }

            if (ChkReusable.Checked == true)
            {
                if (CmbReportType.Text == "Item Stock")
                {
                    int j = 0;
                    Double s1 = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "ItemStockallReusable", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 11;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 8] = "Item Qty";
                    flxGrdRej[0, 10] = "UOM";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 8] = Convert.ToDouble(dt.Rows[j]["ItemQty"]).ToString("F2");
                            flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                        }
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }

            }
            else
            {
                
                if (CmbReportType.Text == "Item Stock")
                {
                    Double s1 = 0;
                    String SCInsp = SW.SWGet_Name("SCInspection", "Tbl_QualitySettingScreen", "1", "1");
                    if (SCInsp == "1")
                    {
                        dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "ItemStockallArrow", TxtCostCenter.Text);
                        if (dt.Rows.Count > 0)
                        {
                            FlxStockArrow.DataSource = null;
                            FlxStockArrow.DataSource = dt;
                            SW.SWRowHeaderNocomp(FlxStockArrow);
                            FlxStockArrow.AutoSizeCols();
                            FlxStockArrow.Visible = true;
                            flxGrdRej.Visible = false;

                        }
                    }
                    else
                    {
                        if (CheckWithGrnno.Checked == true)
                        {
                            int j = 0;
                            dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "ItemStockallGRN", TxtCostCenter.Text);
                            flxGrdRej.Rows.Count = 1;
                            flxGrdRej.Cols.Count = 12;
                            for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                            {
                                flxGrdRej.Cols[k].Visible = false;
                            }
                            flxGrdRej[0, 5] = "Grn No";
                            flxGrdRej[0, 6] = "Item Code";
                            flxGrdRej[0, 7] = "Customer Part No";
                            flxGrdRej[0, 8] = "Item Name";
                            flxGrdRej[0, 9] = "Item Qty";
                            flxGrdRej[0, 11] = "UOM";
                            flxGrdRej.Cols[5].Visible = true;
                            flxGrdRej.Cols[6].Visible = true;
                            flxGrdRej.Cols[7].Visible = true;
                            flxGrdRej.Cols[8].Visible = true;
                            flxGrdRej.Cols[9].Visible = true;
                            flxGrdRej.Cols[10].Visible = false;
                            flxGrdRej.Cols[11].Visible = true;
                            //lirow = 9;
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 1; i <= dt.Rows.Count; i++)
                                {
                                    flxGrdRej.Rows.Add();
                                    flxGrdRej[i, 5] = dt.Rows[j]["GrnNo"].ToString();
                                    flxGrdRej[i, 6] = dt.Rows[j]["ItemCode"].ToString();
                                    flxGrdRej[i, 7] = dt.Rows[j]["CustomerPartNo"].ToString();
                                    flxGrdRej[i, 8] = dt.Rows[j]["ItemName"].ToString();
                                    flxGrdRej[i, 9] = Convert.ToDouble(dt.Rows[j]["ItemQty"]).ToString("F2");
                                    flxGrdRej[i, 11] = dt.Rows[j]["UOM"].ToString();
                                    s1 += Convert.ToDouble(flxGrdRej[i, 9]);
                                    j++;
                                }
                            }
                            flxGrdRej[flxGrdRej.Rows.Count - 1, 9] = Convert.ToString(s1);
                            SW.SWRowHeaderNocomp(flxGrdRej);
                            flxGrdRej.AutoSizeCols();
                            FlxStockArrow.Visible = false;
                            flxGrdRej.Visible = true;
                        }
                        else
                        {

                            int j = 0;
                            dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "ItemStockall", TxtCostCenter.Text);
                            flxGrdRej.Rows.Count = 1;
                            flxGrdRej.Cols.Count = 12;
                            for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                            {
                                flxGrdRej.Cols[k].Visible = false;
                            }
                            flxGrdRej[0, 5] = "Item Code";
                            flxGrdRej[0, 6] = "Customer Part No";
                            flxGrdRej[0, 7] = "Item Name";
                            flxGrdRej[0, 8] = "Item Qty";
                            flxGrdRej[0, 10] = "UOM";
                            flxGrdRej[0, 11] = "QtyInKgs";
                            flxGrdRej.Cols[5].Visible = true;
                            flxGrdRej.Cols[6].Visible = true;
                            flxGrdRej.Cols[7].Visible = true;
                            flxGrdRej.Cols[8].Visible = true;
                            flxGrdRej.Cols[9].Visible = false;
                            flxGrdRej.Cols[10].Visible = true;
                            flxGrdRej.Cols[11].Visible = true;

                            //lirow = 9;
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 1; i <= dt.Rows.Count; i++)
                                {
                                    flxGrdRej.Rows.Add();
                                    flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                                    flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                                    flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                                    flxGrdRej[i, 8] = Convert.ToDouble(dt.Rows[j]["ItemQty"]).ToString("F2");
                                    flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                                    flxGrdRej[i, 11] = dt.Rows[j]["Weight"].ToString();
                                    s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                                    j++;
                                }
                            }
                            flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                            SW.SWRowHeaderNocomp(flxGrdRej);
                            flxGrdRej.AutoSizeCols();
                            FlxStockArrow.Visible = false;
                            flxGrdRej.Visible = true;
                        }
                    }
                }
            }
            
          
           
            if (CmbReportType.Text == "Item Issue Stock")
            {

                Double s1 = 0;
                    int j = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", "", "", TxtLocCode.Text, "ItemIssueStock", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 11;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Issue No";
                    flxGrdRej[0, 6] = "Job Card";
                    flxGrdRej[0, 7] = "Item Code";
                    flxGrdRej[0, 8] = "Item Name";
                    flxGrdRej[0, 10] = "Issue Qty";
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["IssueNo"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 10] = Convert.ToDouble(dt.Rows[j]["IssueQty"]).ToString("F2");

                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 10]);
                        }
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 10] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
           
           
            if (CmbReportType.Text == "Scrap Stock")
            {
                Double s1 = 0;
                int j = 0;
                dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "Scrap", TxtCostCenter.Text);
                //lirow = 9;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                {
                    flxGrdRej.Cols[k].Visible = false;
                }
                flxGrdRej[0, 5] = "Item Code";
                flxGrdRej[0, 6] = "Customer Part No";
                flxGrdRej[0, 7] = "Item Name";
                flxGrdRej[0, 8] = "Item Qty";
                flxGrdRej[0, 10] = "UOM";
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[10].Visible = true;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        flxGrdRej.Rows.Add();
                        flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                        flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                        flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                        flxGrdRej[i, 8] = dt.Rows[j]["Qty"].ToString();
                        flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                        j++;
                        s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                    }

                }
                flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.AutoSizeCols();

            }

            if (CmbReportType.Text == "Return To Party Stock")
            {
                int j = 0;
                Double s1 = 0;
                dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "Return", TxtCostCenter.Text);
                //lirow = 9;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                {
                    flxGrdRej.Cols[k].Visible = false;
                }
                flxGrdRej[0, 3] = "Supplier Code";
                flxGrdRej[0, 4] = "Supplier Name";
                flxGrdRej[0, 5] = "Item Code";
                flxGrdRej[0, 6] = "Customer Part No";
                flxGrdRej[0, 7] = "Item Name";
                flxGrdRej[0, 8] = "Item Qty";
                flxGrdRej[0, 10] = "UOM";
                flxGrdRej.Cols[3].Visible = true;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[10].Visible = true;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        flxGrdRej.Rows.Add();
                        flxGrdRej[i, 3] = dt.Rows[j]["PartyCode"].ToString();
                        flxGrdRej[i, 4] = dt.Rows[j]["PartyName"].ToString();
                        flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                        flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                        flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                        flxGrdRej[i, 8] = dt.Rows[j]["Qty"].ToString();
                        flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                        j++;
                        s1 += Convert.ToDouble(flxGrdRej[i, 8]);
                    }

                }
                flxGrdRej[flxGrdRej.Rows.Count - 1, 8] = Convert.ToString(s1);
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.AutoSizeCols();

            }

            if (CmbReportType.Text == "Customer Stock")
            {
                Double s1 = 0;
                int j = 0;
                dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "CustStock", TxtCostCenter.Text);
                //lirow = 9;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 8;
                for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                {
                    flxGrdRej.Cols[k].Visible = false;
                }
                flxGrdRej[0, 1] = "Customer Code";
                flxGrdRej[0, 2] = "Customer Name";
                flxGrdRej[0, 3] = "Item Code";
                flxGrdRej[0, 4] = "Customer Part No";
                flxGrdRej[0, 5] = "Item Name";
                flxGrdRej[0, 6] = "Item Qty";
                flxGrdRej[0, 7] = "UOM";
                flxGrdRej.Cols[1].Visible = true;
                flxGrdRej.Cols[2].Visible = true;
                flxGrdRej.Cols[3].Visible = true;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        flxGrdRej.Rows.Add();
                        flxGrdRej[i, 1] = dt.Rows[j]["CustCode"].ToString();
                        flxGrdRej[i, 2] = dt.Rows[j]["CustomerName"].ToString();
                        flxGrdRej[i, 3] = dt.Rows[j]["ItemCode"].ToString();
                        flxGrdRej[i, 4] = dt.Rows[j]["CustomerPartNo"].ToString();
                        flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                        flxGrdRej[i, 6] = Convert.ToDouble(dt.Rows[j]["ItemQty"]).ToString("F2");
                        flxGrdRej[i, 7] = dt.Rows[j]["UOM"].ToString();
                        j++;
                        s1 += Convert.ToDouble(flxGrdRej[i, 6]);
                    }

                }
                flxGrdRej[flxGrdRej.Rows.Count - 1, 6] = Convert.ToString(s1);
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.AutoSizeCols();

            }
            if (CmbReportType.Text == "Subcontractor Stock")
            {
                if (chkDc.Checked == true)
                {
                    Double s1 = 0;
                    int j = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "DCStock", TxtCostCenter.Text);
                    //lirow = 9;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 12;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 1] = "SC Code";
                    flxGrdRej[0, 2] = "Sc Name";
                    flxGrdRej[0, 3] = "DC No";
                    flxGrdRej[0, 4] = "DC Date";
                    flxGrdRej[0, 5] = "Jobcard No";
                    flxGrdRej[0, 6] = "Item Code";
                    flxGrdRej[0, 7] = "Customer Part No";
                    flxGrdRej[0, 8] = "Item Name";
                    flxGrdRej[0, 9] = "Item Qty";
                    flxGrdRej[0, 10] = "UOM";
                    flxGrdRej[0, 11] = "Ageing";
                    flxGrdRej.Cols[1].Visible = true;
                    flxGrdRej.Cols[2].Visible = true;
                    flxGrdRej.Cols[3].Visible = true;
                    flxGrdRej.Cols[4].Visible = true;
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    flxGrdRej.Cols[11].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 1] = dt.Rows[j]["ScCode"].ToString();
                            flxGrdRej[i, 2] = dt.Rows[j]["PartyName"].ToString();
                            flxGrdRej[i, 3] = dt.Rows[j]["DcNo"].ToString();
                          //  flxGrdRej[i, 4] = Convert.ToDateTime(dt.Rows[j]["Dcdate"]).ToString("dd/MM/yyyy");
                            flxGrdRej[i, 4] = dt.Rows[j]["Dcdate"].ToString();
                            flxGrdRej[i, 5] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["CustomerPartNo"].ToString();

                            flxGrdRej[i, 8] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 9] = dt.Rows[j]["Qty"].ToString();
                            flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            flxGrdRej[i, 11] = dt.Rows[j]["Ageing"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 9]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 9] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }

            
            else if (ChkTray.Checked == true)
            {
                Double s1 = 0;

                    int j = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "TrayStock", TxtCostCenter.Text);
                    //lirow = 9;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 9;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 1] = "SC Code";
                    flxGrdRej[0, 2] = "Sc Name";
                    flxGrdRej[0, 3] = "DC No";
                    flxGrdRej[0, 4] = "Item Code";
                    flxGrdRej[0, 5] = "Customer Part No";
                    flxGrdRej[0, 6] = "Item Name";
                    flxGrdRej[0, 7] = "Item Qty";
                    flxGrdRej[0, 8] = "UOM";
                    
                    flxGrdRej.Cols[1].Visible = true;
                    flxGrdRej.Cols[2].Visible = true;
                    flxGrdRej.Cols[3].Visible = true;
                    flxGrdRej.Cols[4].Visible = true;
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    //flxGrdRej.Cols[9].Visible = true;
                    //flxGrdRej.Cols[11].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 1] = dt.Rows[j]["ScCode"].ToString();
                            flxGrdRej[i, 2] = dt.Rows[j]["PartyName"].ToString();
                            flxGrdRej[i, 3] = dt.Rows[j]["DcNo"].ToString();
                            flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 5] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["qty"].ToString();

                            flxGrdRej[i, 8] = dt.Rows[j]["Uom"].ToString();
                            //flxGrdRej[i, 9] = dt.Rows[j]["Qty"].ToString();
                            //flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            //flxGrdRej[i, 11] = dt.Rows[j]["Ageing"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 7]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 7] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                

            }
                else if (ChkTray.Checked == false && chkDc.Checked == false && ChkWithoutjob.Checked==false)
                {

                    Double s1 = 0;
                    int j = 0;
                     dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "SCStock", TxtCostCenter.Text);
                    //lirow = 9;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 11;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 1] = "SC Code";
                    flxGrdRej[0, 2] = "Sc Name";
                    flxGrdRej[0, 3] = "Jobcard No";
                    flxGrdRej[0, 4] = "Item Code";
                    flxGrdRej[0, 5] = "Customer Part No";
                    flxGrdRej[0, 6] = "Item Name";
                    flxGrdRej[0, 7] = "Item Qty";
                    flxGrdRej[0, 8] = "UOM";
                    flxGrdRej[0, 9] = "DcNo";
                    flxGrdRej[0, 10] = "DcDate";
                    flxGrdRej.Cols[1].Visible = true;
                    flxGrdRej.Cols[2].Visible = true;
                    flxGrdRej.Cols[3].Visible = true;
                    flxGrdRej.Cols[4].Visible = true;
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[8].Visible = true;
                    flxGrdRej.Cols[9].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 1] = dt.Rows[j]["ScCode"].ToString();
                            flxGrdRej[i, 2] = dt.Rows[j]["PartyName"].ToString();
                            flxGrdRej[i, 3] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 5] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["Qty"].ToString();
                            flxGrdRej[i, 8] = dt.Rows[j]["UOM"].ToString();
                            flxGrdRej[i, 9] = dt.Rows[j]["DcNo"].ToString();
                            flxGrdRej[i, 10] = dt.Rows[j]["DcDate"].ToString();
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 7]);
                        }

                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 7] = Convert.ToString(s1);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
                else if (ChkWithoutjob.Checked == true)
                {
                    Double s1 = 0;

                    int j = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtSuppCode.Text, TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "SCStockWithoutJobcard", TxtCostCenter.Text);
                    //lirow = 9;
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 8;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 1] = "SC Code";
                    flxGrdRej[0, 2] = "Sc Name";
                    flxGrdRej[0, 3] = "Item Code";
                    flxGrdRej[0, 4] = "Customer Part No";
                    flxGrdRej[0, 5] = "Item Name";
                    flxGrdRej[0, 6] = "Item Qty";
                    flxGrdRej[0, 7] = "UOM";
                   
                    flxGrdRej.Cols[1].Visible = true;
                    flxGrdRej.Cols[2].Visible = true;
                    flxGrdRej.Cols[3].Visible = true;
                    flxGrdRej.Cols[4].Visible = true;
                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    //flxGrdRej.Cols[8].Visible = true;
                    //flxGrdRej.Cols[9].Visible = true;
                    //flxGrdRej.Cols[10].Visible = true;

                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 1] = dt.Rows[j]["ScCode"].ToString();
                            flxGrdRej[i, 2] = dt.Rows[j]["PartyName"].ToString();
                           // flxGrdRej[i, 3] = dt.Rows[j]["JobCardNo"].ToString();
                            flxGrdRej[i, 3] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 4] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["Qty"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["UOM"].ToString();
                            //flxGrdRej[i, 9] = dt.Rows[j]["DcNo"].ToString();
                            //flxGrdRej[i, 10] = dt.Rows[j]["DcDate"].ToString();
                            s1 += Convert.ToDouble(flxGrdRej[i, 6]);

                            j++;
                        }

                    }

                   // flxGrdRej.Rows.Add();
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 6] = Convert.ToString(s1);

                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
                
            }
            if (CmbReportType.Text == "Over All Stock Location")
            {
                Double s1 = 0, s2 = 0, s3 = 0, s4 = 0, s5 = 0, s6 = 0, s7 = 0, s8 = 0, s9=0;
                    int j = 0;
                    dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", "", TxtMain.Text, TxtSub.Text, TxtLocCode.Text, "OverAllStock", TxtCostCenter.Text);
                    flxGrdRej.Rows.Count = 1;
                    flxGrdRej.Cols.Count = 20;
                    for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                    {
                        flxGrdRej.Cols[k].Visible = false;
                    }
                    flxGrdRej[0, 5] = "Item Code";
                    flxGrdRej[0, 6] = "Customer Part No";
                    flxGrdRej[0, 7] = "Item Name";
                    flxGrdRej[0, 10] = "UOM";
                    flxGrdRej[0, 11] = "GRN";
                    flxGrdRej[0, 12] = "Inspection";
                    flxGrdRej[0, 13] = "Store Inward";
                    flxGrdRej[0, 14] = "Main Stock";
                    flxGrdRej[0, 15] = "Issue Stock";
                    flxGrdRej[0, 16] = "Part Stock";
                    flxGrdRej[0, 17] = "SubContractor Stock";
                    flxGrdRej[0, 18] = "Rework Stock";
                    flxGrdRej[0, 19] = "Scrap Stock";

                    flxGrdRej.Cols[5].Visible = true;
                    flxGrdRej.Cols[6].Visible = true;
                    flxGrdRej.Cols[7].Visible = true;
                    flxGrdRej.Cols[10].Visible = true;
                    flxGrdRej.Cols[11].Visible = true;
                    flxGrdRej.Cols[12].Visible = true;
                    flxGrdRej.Cols[13].Visible = true;
                    flxGrdRej.Cols[14].Visible = true;
                    flxGrdRej.Cols[15].Visible = true;
                    flxGrdRej.Cols[16].Visible = true;
                    flxGrdRej.Cols[17].Visible = true;
                    flxGrdRej.Cols[18].Visible = true;
                    flxGrdRej.Cols[19].Visible = true;
                    //lirow = 9;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            flxGrdRej.Rows.Add();
                            flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                            flxGrdRej[i, 6] = dt.Rows[j]["CustomerPartNo"].ToString();
                            flxGrdRej[i, 7] = dt.Rows[j]["ItemName"].ToString();
                            flxGrdRej[i, 10] = dt.Rows[j]["UOM"].ToString();
                            flxGrdRej[i, 11] = Convert.ToDouble(dt.Rows[j]["PndQty"]).ToString("F2");
                            flxGrdRej[i, 12] = Convert.ToDouble(dt.Rows[j]["InspPnd"]).ToString("F2");
                            flxGrdRej[i, 13] = Convert.ToDouble(dt.Rows[j]["RetPnd"]).ToString("F2");
                            flxGrdRej[i, 14] = Convert.ToDouble(dt.Rows[j]["MainStock"]).ToString("F2");
                            flxGrdRej[i, 15] = Convert.ToDouble(dt.Rows[j]["issstk"]).ToString("F2");
                            flxGrdRej[i, 16] = Convert.ToDouble(dt.Rows[j]["PartStk"]).ToString("F2");
                            flxGrdRej[i, 17] = Convert.ToDouble(dt.Rows[j]["ScStock"]).ToString("F2");
                            flxGrdRej[i, 18] = Convert.ToDouble(dt.Rows[j]["ReworkStock"]).ToString("F2");
                            flxGrdRej[i, 19] = Convert.ToDouble(dt.Rows[j]["ScrapStock"]).ToString("F2");
                            j++;
                            s1 += Convert.ToDouble(flxGrdRej[i, 11]);
                            s2 += Convert.ToDouble(flxGrdRej[i, 12]);
                            s3 += Convert.ToDouble(flxGrdRej[i, 13]);
                            s4 += Convert.ToDouble(flxGrdRej[i, 14]);
                            s5 += Convert.ToDouble(flxGrdRej[i, 15]);
                            s6 += Convert.ToDouble(flxGrdRej[i, 16]);
                            s7 += Convert.ToDouble(flxGrdRej[i, 17]);
                            s8 += Convert.ToDouble(flxGrdRej[i, 18]);

                            s9 += Convert.ToDouble(flxGrdRej[i, 19]);
                        }
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 11] = Convert.ToString(s1);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 12] = Convert.ToString(s2);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 13] = Convert.ToString(s3);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 14] = Convert.ToString(s4);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 15] = Convert.ToString(s5);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 16] = Convert.ToString(s6);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 17] = Convert.ToString(s7);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 18] = Convert.ToString(s8);
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 19] = Convert.ToString(s9);
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
            // Cut bit stock details 
            if (CmbReportType.Text == "CutBit Stock")
            {
                int j = 0;
                Double s1 = 0;
                flxGrdRej.BringToFront();
                dt = BL.SelectRejectionStock("", TxtItemCode.Text, "", TxtFrom.Text, TxtTo.Text, "", TxtLocCode.Text, "CutBit Stock","");
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                for (int k = 1; k <= flxGrdRej.Rows.Count; k++)
                {
                    flxGrdRej.Cols[k].Visible = false;
                }
                flxGrdRej[0, 5] = "Item Code";
                flxGrdRej[0, 6] = "Item Name";
                flxGrdRej[0, 8] = "UOM";
                flxGrdRej[0, 7] = "Item Qty";

                //  flxGrdRej[0, 3] = "JobCard No";
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                
                //flxGrdRej.Cols[3].Visible = true;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        flxGrdRej.Rows.Add();
                        flxGrdRej[i, 5] = dt.Rows[j]["ItemCode"].ToString();
                        flxGrdRej[i, 6] = dt.Rows[j]["ItemName"].ToString();
                        flxGrdRej[i, 7] = dt.Rows[j]["ItemQty"].ToString();
                        flxGrdRej[i, 8] = dt.Rows[j]["UOM"].ToString();

                        j++;


                        s1 += Convert.ToDouble(flxGrdRej[i, 7]);
                    }
                    flxGrdRej[flxGrdRej.Rows.Count - 1, 7] = Convert.ToString(s1);
                    flxGrdRej.Subtotal(AggregateEnum.Clear);

                    flxGrdRej.Subtotal(AggregateEnum.Sum, 1, -1, 8, "GrandTotal");
                    flxGrdRej.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    SW.SWRowHeaderNocomp(flxGrdRej);
                    flxGrdRej.AutoSizeCols();
                }
            }

    
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else
                {
                    Callsearch("GRNNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtGrnNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GRNNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                TxtGrnNo.Clear();
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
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
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                if (CmbReportType.Text == "Part Stock")
                {
                    Callsearch("PartStock");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }

                else if (CmbReportType.Text == "Over All Stock Location")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
                else if (CmbReportType.Text == "Customer Stock")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                if (CmbReportType.Text == "Part Stock")
                {
                    Callsearch("PartStock");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }

                else if (CmbReportType.Text == "Over All Stock Location")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
                else if (CmbReportType.Text == "Customer Stock")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtItemName.Clear();
                    TxtItemCode.Clear();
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
                    else if (CmbReportType.Text == "")
                    {
                        MessageBox.Show("Select The Report Type", SW.strCompanyName);
                        CmbReportType.Focus();
                    }
                    if (CmbReportType.Text == "Part Stock")
                    {
                        Callsearch("PartStock");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }

                    else if (CmbReportType.Text == "Over All Stock Location")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else if (CmbReportType.Text == "Customer Stock")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtItemCode.Clear();
                TxtItemName.Clear();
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
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtInspNo.Clear();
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
                if (TxtLocCode.Text == "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }
                    else if (CmbReportType.Text == "")
                    {
                        MessageBox.Show("Select The Report Type", SW.strCompanyName);
                        CmbReportType.Focus();
                    }

                    else
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtInspNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                LblHp3.Visible = true;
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
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                    else if (CmbReportType.Text == "")
                    {
                        MessageBox.Show("Select The Report Type", SW.strCompanyName);
                        CmbReportType.Focus();
                    }

                    else
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            ChkTray.Visible = false;
            ChkTray.Checked = false;
            TxtGrnNo.Clear();
            TxtInspNo.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSuppCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtMain.Clear();
            TxtSub.Clear();
            TxtMainName.Clear();
            TxtSubName.Clear();
            CmbReportType.Text = "";
            GrdRejStock.Rows.Clear();
            flxGrdRej.Rows.Count = 1;
            ChkWithJobcardFG.Checked = false;
            CheckWithGrnno.Checked = false;
            ChkWithoutjob.Checked = false;
            CmbExport.Text = "Excel";
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
            FlxStockArrow.DataSource=null;
            FlxStockArrow.Visible = false;
            flxGrdRej.Visible = true;
            FlexInner.Rows.Count = 1;
            
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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
                CmbReportType.Focus();
                flxGrdRej.Rows.Count = 1;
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

        private void CmbReportType_TextChanged(object sender, EventArgs e)
        {
         
            if (CmbReportType.Text == "Rejection Stock")
            {
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtMain.Clear();
                TxtSub.Clear();
                TxtMainName.Clear();
                TxtSubName.Clear();
                TxtGrnNo.Visible = true;
                TxtInspNo.Visible = true;
                TxtSuppCode.Visible = true;
                TxtSuppName.Visible = true;
                LblGRNNo.Visible = true;
                LblInspNo.Visible = true;
                LblSupplierCode.Visible = true;
                LblCus.Visible = false;
                flxGrdRej.Cols[1].Visible = true;
                flxGrdRej.Cols[2].Visible = true;
                flxGrdRej.Cols[3].Visible = true;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[9].Visible = true;
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                //flxGrdRej.Cols[10].Visible = false;
                //flxGrdRej.Cols[11].Visible = false;
                //flxGrdRej.Cols[12].Visible = false;
                //flxGrdRej.Cols[13].Visible = false;
                //flxGrdRej.Cols[14].Visible = false;
                //flxGrdRej.Cols[15].Visible = false;
                //flxGrdRej.Cols[16].Visible = false;
                //flxGrdRej.Cols[17].Visible = false;
                //flxGrdRej.Cols[18].Visible = false;
                //flxGrdRej.Cols[19].Visible = false;
                //for (int k = flxGrdRej.Cols.Count - 1; k > 9; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}

                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                Lblsc.Visible = false;
                GrpLocation.Visible = false;

            }
            if (CmbReportType.Text == "FG Stock" || CmbReportType.Text == "Rework Stock" || CmbReportType.Text == "PDI Stock")
            {
                label2.Visible = true;
                TxtCustomerPartNo.Visible = true;
                if (CmbReportType.Text == "Rework Stock")
                {
                    label2.Visible = false;
                    TxtCustomerPartNo.Visible = false;
                }
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtMain.Clear();
                TxtSub.Clear();
                TxtMainName.Clear();
                TxtSubName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                LblCus.Visible = false;
                LblSupplierCode.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                flxGrdRej.Cols[5].Visible = false;
                //flxGrdRej.Cols[9].Visible = false;
                //flxGrdRej.Cols[10].Visible = false;
                //flxGrdRej.Cols[11].Visible = false;
                //flxGrdRej.Cols[12].Visible = false;
                //flxGrdRej.Cols[13].Visible = false;
                //flxGrdRej.Cols[14].Visible = false;
                //flxGrdRej.Cols[15].Visible = false;
                //flxGrdRej.Cols[16].Visible = false;
                //flxGrdRej.Cols[17].Visible = false;
                //flxGrdRej.Cols[18].Visible = false;
                //flxGrdRej.Cols[19].Visible = false;

                //for (int k = flxGrdRej.Cols.Count -1; k > 19; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}
                Lblsc.Visible = false;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                GrpLocation.Visible = false;
            }

            if (CmbReportType.Text == "Item Stock" || CmbReportType.Text == "Item Stock Vs LotNo")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                LblMain.Visible = true;
                LblSub.Visible = true;
                TxtMainName.Visible = true;
                TxtSubName.Visible = true;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblCus.Visible = false;
                Lblsc.Visible = false;
                LblSupplierCode.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                flxGrdRej.Cols[5].Visible = false;
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[10].Visible = true;
                //flxGrdRej.Cols[11].Visible = false;
                //flxGrdRej.Cols[12].Visible = false;
                //flxGrdRej.Cols[13].Visible = false;
                //flxGrdRej.Cols[14].Visible = false;
                //flxGrdRej.Cols[15].Visible = false;
                //flxGrdRej.Cols[16].Visible = false;
                //flxGrdRej.Cols[17].Visible = false;
                //flxGrdRej.Cols[18].Visible = false;
                //flxGrdRej.Cols[19].Visible = false;
                //for (int k = flxGrdRej.Cols.Count - 1; k > 19; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}
                GrpLocation.Visible = false;
            }
            if (CmbReportType.Text == "Item Stock Vs LotNo")
            {
                //label1.Visible = true;
                label3.Visible = true;
                txtLotno.Visible = true;
                TxtMain.Clear();
                TxtSub.Clear();
                groupBox1.Visible = false;
                label1.Visible = false;
                TxtCostCenter.Visible = false;
            }
            if (CmbReportType.Text == "Item Stock")
            {
                label1.Visible = false;
                label3.Visible = false;
                txtLotno.Visible = false;
                groupBox1.Visible = false;
                label1.Visible = true;
                TxtCostCenter.Visible = true;
            }
            if (CmbReportType.Text == "Scrap Stock")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = true;
                LblSub.Visible = true;
                TxtMainName.Visible = true;
                TxtSubName.Visible = true;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                GrpLocation.Visible = false;
                LblSupplierCode.Visible = false;
                LblCus.Visible = false;
                Lblsc.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                flxGrdRej.Cols[5].Visible = false;
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[10].Visible = true;

            }

            if (CmbReportType.Text == "Over All Stock Location")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 20;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = true;
                LblSub.Visible = true;
                TxtMainName.Visible = true;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                TxtSubName.Visible = true;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblCus.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;

                LblSupplierCode.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                flxGrdRej.Cols[5].Visible = false;
                flxGrdRej.Cols[8].Visible = false;
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[10].Visible = true;
                flxGrdRej.Cols[11].Visible = true;
                flxGrdRej.Cols[12].Visible = true;
                flxGrdRej.Cols[13].Visible = true;
                flxGrdRej.Cols[14].Visible = true;
                flxGrdRej.Cols[15].Visible = true;
                flxGrdRej.Cols[16].Visible = true;
                flxGrdRej.Cols[17].Visible = true;
                flxGrdRej.Cols[18].Visible = true;
                flxGrdRej.Cols[19].Visible = true;
                Lblsc.Visible = false;
                GrpLocation.Visible = false;
                //for (int k = flxGrdRej.Cols.Count - 1; k > 19; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}
            }

            if (CmbReportType.Text == "Stock Statement")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                LblFrom.Visible = true;
                LblTo.Visible = true;
                TxtFrom.Visible = true;
                TxtTo.Visible = true;
                flxGrdRej.Rows.Count = 1;
                //flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtMain.Clear();
                TxtSub.Clear();
                TxtMainName.Clear();
                TxtSubName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                label6.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                label6.Visible = false;
                LblSupplierCode.Visible = false;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                LblCus.Visible = false;
                GrpLocation.Visible = true;
                Lblsc.Visible = false;
            }

            if (CmbReportType.Text == "Part Stock")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                TxtSuppName.Visible = false;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblSupplierCode.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                LblCus.Visible = false;

                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[10].Visible = true;
              

                //flxGrdRej.Cols[12].Visible = false;
                //flxGrdRej.Cols[13].Visible = false;
                //flxGrdRej.Cols[14].Visible = false;
                //flxGrdRej.Cols[15].Visible = false;
                //flxGrdRej.Cols[16].Visible = false;
                //flxGrdRej.Cols[17].Visible = false;
                //flxGrdRej.Cols[18].Visible = false;
                //flxGrdRej.Cols[19].Visible = false;
                //for (int k = flxGrdRej.Cols.Count - 1; k > 19; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}
                Lblsc.Visible = false;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                GrpLocation.Visible = false;
            }
            if (CmbReportType.Text == "")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtGrnNo.Visible = true;
                TxtInspNo.Visible = true;
                TxtSuppCode.Visible = true;
                TxtSuppName.Visible = true;
                LblGRNNo.Visible = true;
                LblInspNo.Visible = true;
                chkDc.Checked = false;
                chkDc.Visible = false;
                LblSupplierCode.Visible = true;
                LblCus.Visible = false;
                flxGrdRej.Cols[1].Visible = true;
                flxGrdRej.Cols[2].Visible = true;
                flxGrdRej.Cols[3].Visible = true;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[9].Visible = true;
                flxGrdRej.Cols[10].Visible = true;
                //for (int k = flxGrdRej.Cols.Count - 1; k > 19; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}
                Lblsc.Visible = false;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;

            }

            if (CmbReportType.Text == "Return To Party Stock")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = true;
                TxtSuppName.Visible = true;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = true;
                LblSub.Visible = true;
                Lblsc.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                TxtMainName.Visible = true;
                TxtSubName.Visible = true;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblSupplierCode.Visible = true;
                LblCus.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[10].Visible = true;

                GrpLocation.Visible = false;

            }

            if (CmbReportType.Text == "Customer Stock")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 10;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = true;
                TxtSuppName.Visible = true;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                LblMain.Visible = true;
                LblSub.Visible = true;
                TxtMainName.Visible = true;
                TxtSubName.Visible = true;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblSupplierCode.Visible = false;
                LblCus.Visible = true;
                LblSupplierCode.Text = "Customer Name";
                flxGrdRej.Cols[1].Visible = true;
                flxGrdRej.Cols[2].Visible = true;
                flxGrdRej.Cols[3].Visible = true;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[9].Visible = true;
                GrpLocation.Visible = false;
                Lblsc.Visible = false;
            }
            if (CmbReportType.Text == "Subcontractor Stock")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = true;
                TxtSuppName.Visible = true;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblCus.Visible = false;
                LblSupplierCode.Visible = false;
                chkDc.Visible = true;
                
                ChkTray.Visible = true;
                flxGrdRej.Cols[1].Visible = true;
                flxGrdRej.Cols[2].Visible = true;
                flxGrdRej.Cols[3].Visible = true;
                flxGrdRej.Cols[4].Visible = true;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[9].Visible = true;
                flxGrdRej.Cols[10].Visible = true;
                GrpLocation.Visible = false;
                Lblsc.Visible = true;

            }
            if (CmbReportType.Text == "Item Issue Stock")
            {
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                TxtInspNo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                TxtGrnNo.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                ChkTray.Checked = false;
                ChkTray.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblCus.Visible = false;
                Lblsc.Visible = false;
                LblSupplierCode.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                flxGrdRej.Cols[5].Visible = false;
                flxGrdRej.Cols[9].Visible = false;
                flxGrdRej.Cols[10].Visible = true;
                //flxGrdRej.Cols[11].Visible = false;
                //flxGrdRej.Cols[12].Visible = false;
                //flxGrdRej.Cols[13].Visible = false;
                //flxGrdRej.Cols[14].Visible = false;
                //flxGrdRej.Cols[15].Visible = false;
                //flxGrdRej.Cols[16].Visible = false;
                //flxGrdRej.Cols[17].Visible = false;
                //flxGrdRej.Cols[18].Visible = false;
                //flxGrdRej.Cols[19].Visible = false;
                //for (int k = flxGrdRej.Cols.Count - 1; k > 19; k--)
                //{
                //    flxGrdRej.Cols[k].Visible = false;
                //}
                GrpLocation.Visible = false;
            }
            

            
        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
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
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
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
                flxGrdRej.Rows.Count = 1;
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
                    
                    flxGrdRej.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
            }
        }

        private void TxtMain_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtMain_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtMain_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_Enter(object sender, EventArgs e)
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

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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

        private void TxtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_Leave(object sender, EventArgs e)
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

        private void TxtSub_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void TxtSub_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtSub_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtSub_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtSub_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtMain_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSub_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtMainName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else if (CmbReportType.Text == "Over All Stock Location")
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }
                else if (CmbReportType.Text == "Customer Stock")
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }
                else
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }

                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }

                    else if (CmbReportType.Text == "Over All Stock Location")
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else if (CmbReportType.Text == "Customer Stock")
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtMainName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainName_KeyPress(object sender, KeyPressEventArgs e)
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
                    else if (CmbReportType.Text == "")
                    {
                        MessageBox.Show("Select The Report Type", SW.strCompanyName);
                        CmbReportType.Focus();
                    }

                    else if (CmbReportType.Text == "Over All Stock Location")
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else if (CmbReportType.Text == "Customer Stock")
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);

                    }
                    else
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtMainName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else if (CmbReportType.Text == "Over All Stock Location")
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
                else if (CmbReportType.Text == "Customer Stock")
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);

                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_Enter(object sender, EventArgs e)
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

        private void TxtSubName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else if (CmbReportType.Text == "Over All Stock Location")
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else if (CmbReportType.Text == "Customer Stock")
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtSubName.Clear();
                    TxtSub.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_KeyPress(object sender, KeyPressEventArgs e)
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
                    else if (CmbReportType.Text == "")
                    {
                        MessageBox.Show("Select The Report Type", SW.strCompanyName);
                        CmbReportType.Focus();
                    }

                    else if (CmbReportType.Text == "Over All Stock Location")
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else if (CmbReportType.Text == "Customer Stock")
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtSubName.Clear();
                TxtSub.Clear();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        

        private void TxtSubName_Leave(object sender, EventArgs e)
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

        private void TxtSubName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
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

        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCat.Checked == true)
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, false);
                }
            }
        }

        private void CmblocationDetails()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectRejectionStock("", "", "", "","","","", "AllLocation","");
            if (dt.Rows.Count > 0)
            {
                ChkListMainGroup.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ChkListMainGroup.Items.Add(dt.Rows[i]["LocationCode"].ToString());
                }
            }
        }

        private void TxtCustomerPartNo_DoubleClick(object sender, EventArgs e)
        {          
            Callsearch("CustomerPartNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
            FrmV.Show(this);
        }

        private void TxtCustomerPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("CustomerPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtCustomerPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CustomerPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void CmbReportType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbReportType.Text == "Item Stock")
            {
                ChkReusable.Visible = true;
                ChkWithoutjob.Visible = false;
                ChkWithoutjob.Visible = false;
                CheckWithGrnno.Visible = true;
            }
            else
            {
                CheckWithGrnno.Visible = false;
            }
            if (CmbReportType.Text == "Subcontractor Stock")
            {
                ChkWithoutjob.Visible = true;
            }
            else
            {
                ChkWithoutjob.Visible = false;
            }
            if (CmbReportType.Text == "FG Stock" || CmbReportType.Text == "Rework Stock" || CmbReportType.Text == "PDI Stock")
            {
                ChkWithJobcardFG.Visible = true;
            }
            else
            {
                ChkWithJobcardFG.Visible = false;
            }
            
            if (CmbReportType.Text == "CutBit Stock")
            {
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 11;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtMain.Clear();
                TxtSub.Clear();
                TxtMainName.Clear();
                TxtSubName.Clear();
                TxtGrnNo.Visible = false;
                TxtInspNo.Visible = false;
                TxtSuppCode.Visible = false;
                TxtSuppName.Visible = false;
                LblGRNNo.Visible = false;
                LblInspNo.Visible = false;
                LblSupplierCode.Visible = false;
                LblCus.Visible = false;
                flxGrdRej.Cols[1].Visible = false;
                flxGrdRej.Cols[2].Visible = false;
                flxGrdRej.Cols[3].Visible = false;
                flxGrdRej.Cols[4].Visible = false;
                flxGrdRej.Cols[5].Visible = true;
                flxGrdRej.Cols[6].Visible = true;
                flxGrdRej.Cols[7].Visible = true;
                flxGrdRej.Cols[8].Visible = true;
                flxGrdRej.Cols[9].Visible = false;
                label2.Visible = false;
                TxtCustomerPartNo.Visible = false;
                chkDc.Checked = false;
                chkDc.Visible = false;
                TxtMain.Visible = false;
                TxtSub.Visible = false;
                LblMain.Visible = false;
                LblSub.Visible = false;
                TxtMainName.Visible = false;
                TxtSubName.Visible = false;
                Lblsc.Visible = false;
                GrpLocation.Visible = false;
                label1.Visible = false;
                TxtCostCenter.Visible = false;
                ChkWithoutjob.Visible = false;

            }
        }

        private void TxtCostCenter_DragDrop(object sender, DragEventArgs e)
        {

        }

        private void TxtCostCenter_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("CostCenter");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
            FrmV.Show(this);
        }

        private void TxtCostCenter_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("CostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void txtLotno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else
                {
                    Callsearch("LotNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtLotno_Enter(object sender, EventArgs e)
        {
            lbllothelp.Visible = true;
        }

        private void txtLotno_Leave(object sender, EventArgs e)
        {
            lbllothelp.Visible = false;
        }

        private void txtLotno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LotNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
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

        private void txtLotno_KeyPress(object sender, KeyPressEventArgs e)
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
                    else if (CmbReportType.Text == "")
                    {
                        MessageBox.Show("Select The Report Type", SW.strCompanyName);
                        CmbReportType.Focus();
                    }
                    else
                    {
                        Callsearch("LotNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RejStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                //TxtMainName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flxGrdRej_Click(object sender, EventArgs e)
        {

        }

        private void chkDc_CheckedChanged(object sender, EventArgs e)
        {
            if (chkDc.Checked == true)
            {
                ChkTray.Checked = false;
            }
        }

        private void ChkTray_CheckedChanged(object sender, EventArgs e)
        {
            
            if (ChkTray.Checked == true)
            {
                chkDc.Checked = false;
            }
        }

        private void flxGrdRej_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space)
            {
                if (CmbReportType.Text == "CutBit Stock")
                {
                    flxGrdRej.SendToBack();
                    FlexInner.BringToFront();
                    FlexInner.Rows.Count = 1;
                    FlexInner.Rows.Count = 2;
                    DataTable DT = new DataTable();
                    int row = flxGrdRej.Row;
                    DT = BL.SelectRejectionStock("", Convert.ToString(flxGrdRej[row, 5]), "", "", "", "", TxtLocCode.Text, "CutBit Details","");
                    if (DT.Rows.Count > 0)
                    {
                        int j = 0;
                        for (int i = 1; i <= DT.Rows.Count; i++)
                        {
                            FlexInner.Rows.Add();
                            FlexInner[i, 1] = DT.Rows[j]["ItemCode"].ToString();
                            FlexInner[i, 2] = DT.Rows[j]["ItemName"].ToString();
                            FlexInner[i, 3] = DT.Rows[j]["Length"].ToString();
                            FlexInner[i, 4] = DT.Rows[j]["Width"].ToString();
                            FlexInner[i, 5] = DT.Rows[j]["Thick"].ToString();
                            FlexInner[i, 6] = DT.Rows[j]["QtyInKgs"].ToString();
                            FlexInner[i, 7] = DT.Rows[j]["QtyInNos"].ToString();
                            j++;
                        }
                        SW.SWRowHeaderNocomp(FlexInner);
                        FlexInner.AutoSizeCols();
                    }
                }
            }
        }

        private void FlxStockArrow_Click(object sender, EventArgs e)
        {

        }

    }
}



            
      